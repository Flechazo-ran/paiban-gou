# thesis-format P3：Word 初稿输入 Implementation Plan

> 项目已更名为排版狗（paiban-gou），本文写于更名前，文中的 thesis-format 指的就是它。

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 把一份格式混乱的 Word 初稿（.docx）走完 `analyze`、人工确认、`build`，得到按北京印刷学院格式排好的副本：原文件不动，图片、公式（OMML 和 MathType 对象）、超链接、脚注、批注都留在原位置，关系 id 不变；最后由用户拿自己的真实初稿在 WPS 里核对。

**Architecture:** `analyze/docx_analyzer.py` 按设计文档 §6.1 的优先级给初稿正文里的每个段落、表格标角色和置信度，写成 `structure.json`（旧的封面、目录、声明页标成 `discard`）。`build/from_docx.py` 把初稿读进内存（原文件只读），把正文拆开，对每一块在原 XML 元素上做就地修改（清直接格式、套样式、去手写标题编号、引用改上标、表格改三线表、公式套版式），再按配置的顺序把它们放回去，中间插入生成的标题、目录域、声明页，用 P2 共用的 `layout/` 重建分节、页眉、页脚、设置，最后复用 P2 的 `selfcheck`，再加一道关系和内容类型的一致性检查。因为元素本身不复制，图片、OLE 对象、超链接、脚注、批注的 rId 都不会变。

**Tech Stack:** Python 3.10+、python-docx ≥ 1.2、lxml、pydantic、pytest、uv。没有新增依赖。

---

## 范围和前提

- 对应设计文档 `docs/specs/2026-12-05-thesis-format-design.md` 的 §6 开头的 structure.json、§6.1 全部、§7 里 Word 初稿那一路，以及 §3.3 第 17、22～28 条，还有路线图里的 P3。
- **不做**：`check` 和 `format` 子命令、§8 的完整检查（P4）；SKILL.md、CI、渲染测试（P4）；Markdown 路线（P2 已完成，这份计划只在 CLI 里按文件类型分派）；续表（用户手动）；真实 MathType 对象的生成（代码造不出来，放在最后的人工检查点）；宽度未知的公式对象（MathType）改三列表格（见「设计文档里的矛盾和做不到的地方」第 5 条）。
- **前提**：P2 已经完成。计划不要求仓库停在某个固定提交，Task 1 第 1 步检查的是**接口和基线**：P3 用到的 P2 接口都能导入（列表见该步骤），P2 的全部测试通过（写计划时是 `471 passed, 1 skipped`，数字不同没关系，只要没有失败）。所有命令在仓库根目录执行，用 `uv run …`。
- 这份计划**复用** P2 的共用排版层，不另起一套：`layout/styles.py`（整张样式表）、`layout/sections.py`（分节、页眉页脚）、`layout/toc.py`（目录域、图表清单）、`layout/declaration.py`（声明页）、`layout/settings.py`、`layout/tables.py` 里的边框线宽函数、`layout/equations.py` 里的无边框三列表格、`layout/citations.py` 里的 `split_citations`、`layout/footnotes.py` 里的设置位置常量、`layout/package.py` 的确定性保存，以及 `build/selfcheck.py`。`BuildResult`、`BuildWarning`、`refuse_overwrite`、`is_symbol_heading` 也直接用。P2 的任何源文件都**不改**，只改两处：`cli.py`（加 `.docx` 分派和 `--partial`）和 `tests/test_cli_analyze.py`（那里有一个测试断言「Word 还不支持」，现在不成立了）。
- 新增的测试放在 `tests/word_draft/` 里，和 P2 的测试分开。这个目录有自己的 `conftest.py` 和样本生成模块 `docx_samples.py`（pytest 会把测试文件所在的目录放进 `sys.path`，所以测试里可以直接 `from docx_samples import …`）。
- 每个任务结束提交一次。提交信息用英文、Conventional Commits 格式，结尾的 `Co-Authored-By` 行写 `Claude Opus 5.5 <noreply@anthropic.com>`；执行时由执行者换成自己的署名。代码注释用英文，面向用户的提示和报错用中文。

### 这份计划的代码验证过什么、没验证什么

计划里的每一段代码，都是先在 `mktemp -d` 里的 `git clone` 上（基于 `dee9a67`，`uv sync`）写出来、跑通，再写进计划的。写完计划以后又做了一次**重放**：另起一个干净的克隆，让脚本从计划文本里取出带 `path=` 标记的代码块、按任务顺序写入，再运行每一步的命令，核对「预期」里写的失败或通过的个数。重放的结果见文末的「重放记录」，代码和计划是同一份文本，没有手抄的环节。

- 测试在重放结束时一共 `762 passed, 11 skipped`（P2 结束时是 `471 passed, 1 skipped`），设了 `OOXML_XSD_DIR` 后 `773 passed`。新增的测试放在 `tests/word_draft/`，加上 `tests/test_cli_analyze.py` 里换掉的那一个。
- 用 `OOXML_XSD_DIR`（ECMA-376 Transitional 的 `wml.xsd`，路径取自 P1 记录的 XSD 目录）校验了生成文档的每一个 `word/*.xml` 部件，**样本草稿本身**的正文、脚注、批注也过了校验（文本框样本除外，`mc:AlternateContent` 要先由 Word 处理）。这些校验是可选测试，没有 XSD 时跳过。
- 故意改坏代码做了七次变异检查（去掉表格单元格里的上标、不删旧页眉页脚、清格式时多留字体、去掉图题要挨着图的判断、丢掉块之间的书签批注标记、不替换输出文件、让 `set_bold` 对 `b=0` 不起作用），对应的测试都会失败。其中一次变异暴露了一个真的缺陷：`style_range` 用 `id()` 给 lxml 元素去重，元素被回收后 `id()` 会复用，导致引用标注漏设上标甚至死循环；已改成用列表和 `is` 比较。

**没有验证的**：本机没有 Word、WPS（命令行）和 LibreOffice，没有渲染过任何一页。schema 校验通过只说明元素结构合法，不等于 Word 一定能打开，更不等于排出来对。**真实的 MathType 对象没有验证过**：测试里的 OLE 对象是用代码造的「像 MathType 的」对象（有预览图、嵌入的二进制和 `ProgID="Equation.DSMT4"`，内容是假的）。真实初稿里对象的结构（比如 WPS 另存过的、带 VML 的、没有预览图的）可能不同。这些都集中在最后一个任务的人工检查里，标成 **【需在 WPS 里人工核对】**，Word 和 LibreOffice 的项一律记「未验证」。

## 研究结论（设计文档里的三个待核假设）

### 1. `Document.save` 会不会丢掉 python-docx 不认识的部件

**不会，除非那个部件没有任何关系指向它。** 在 python-docx 1.2.0 上实测（`Task 8` 的测试 `test_parts_that_python_docx_has_no_class_for_survive_the_copy` 固化了这个结论）：

- python-docx 打开文件时，顺着关系把每个可达的部件读进来。认识的（document、styles、settings、numbering、comments、header、footer）解析成 XML，不认识的（customXml、OLE 嵌入的 `oleObject1.bin`、`vmlDrawing`、footnotes、webSettings、fontTable、theme、缩略图）读成通用的 `Part`，保存时原样写回字节。重新保存后这些部件、它们的关系 id 和内容类型都还在。
- `[Content_Types].xml` 是保存时按**当前可达的部件**重新生成的，所以删掉一个部件的关系以后，它的内容类型条目也跟着没了，不会留下悬空条目。
- 没有任何关系指向的「孤儿部件」不会被写出来。实测：手动造一个不挂关系的部件，保存后文件里没有它。真实的 Word 文件里这种部件很少见，丢了也没有任何东西引用它。
- 所以**不需要**改成直接操作 zip 包。代价：python-docx 会重新序列化它解析过的部件（`document.xml`、`styles.xml`、`settings.xml`、`numbering.xml`、`comments.xml`），内容语义不变，但字节和原文件不同。设计文档 §3.3 第 17 条的「复制原文件」在这里的含义是：原文件只读，副本在内存里改，保存到新路径；不是字节级的复制。

### 2. 删掉页眉页脚的部件和关系以后，会不会留下悬空引用

做法：先把正文里所有 `w:sectPr`（连同里面的 `headerReference`、`footerReference`）清掉（清段落格式时一并丢掉），再用 `part.rels.pop(rId)` 删除文档部件上类型为 `header`、`footer` 的关系，以及旧样式表的副本 `stylesWithEffects`（Word 2010 留下的、带主题字体的旧样式拷贝）。这些部件因此不可达，保存时不会写出。之后 `layout/sections.py` 新建的页眉页脚由 python-docx 用 `package.next_partname` 命名，旧部件已经不在可达集合里，所以不会重名。

检查用 `verify_package`（`build/docx_package.py`）：读**所有** `.rels`（根 `_rels/.rels`、VML 部件自己的关系文件都算），每条内部关系的目标部件都要在包里，主部件要存在，根关系里要有指向主文档的 `officeDocument`；每个 `.xml`、`.vml` 部件里用到的 `r:id`、`r:embed`、`r:link`、`o:relid` 都要在**这个部件自己的**关系文件里有对应；每个 `word/*.xml` 都要有自己的内容类型（不能只靠 `Default Extension="xml"`），内容类型里列出的部件都要存在；再查锚点：书签成对且 id 不重复、超链接指向的书签存在、批注范围成对且 id 在 `comments.xml` 里、脚注尾注引用的 id 在 `footnotes.xml`、`endnotes.xml` 里。这个检查做进了 `build` 的自检里（和 P2 的 `selfcheck` 一起），测试里逐项篡改文件验证它能报出问题。

### 3. 修订要覆盖哪些元素

以 ECMA-376 Transitional 的 `wml.xsd` 为准：类型派生自 `CT_TrackChange` 的元素，有 `ins`、`del`、`moveFrom`、`moveTo`、`rPrChange`、`pPrChange`、`sectPrChange`、`tblPrChange`、`tblPrExChange`、`tcPrChange`、`trPrChange`、`numberingChange`、`cellIns`、`cellDel`、`cellMerge`、`customXml{Ins,Del,MoveFrom,MoveTo}RangeStart`（以及它们共用类型的 `comment`，批注不算修订）。再加上两类不派生自 `CT_TrackChange` 但同属修订的：`moveFromRangeStart`、`moveToRangeStart`（移动范围的起点）和 `tblGridChange`（表格列宽修订）。`docx_preflight.REVISION_LABELS` 列了全部 22 个元素名；`test_every_tracked_change_element_of_the_schema_is_covered` 在有 XSD 时从 `wml.xsd` 里重新推出这个集合，确认没有漏。

检测范围是**包里所有 `.xml` 部件**（正文、页眉页脚、脚注、尾注、批注、样式、编号、customXml）。页眉页脚虽然会被删掉，里面有修订也要先停下来：§6.1 说有修订就停，程序不替用户决定。某个 `.xml` 部件解析失败也是错误（`word/…xml 不是合法的 XML`），不能跳过它，否则它里面的修订会被漏掉。每一类修订在测试里都有一个真的运行的样例（22 个元素名各一个），另有一个「`REVISION_LABELS` 的每个键都有样例」的测试。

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
- 正文最外层除了段落、表格、内容控件，还可能有书签和批注范围的标记、`w:permStart`，以及 `w:altChunk`、`w:customXml` 这类容器。前一类要跟着相邻的块保留，后一类 build 没法安全地放回去，所以在 analyze 和 build 的开头（`preflight` 里的 `check_body`）就报错，写明是第几个子节点。
- lxml 的元素代理对象被回收后，`id()` 会被别的元素复用。凡是要「这个元素处理过没有」的地方都不能用 `id(element)` 做集合的键（`style_range` 里踩过），要么留着元素本身用 `is` 比较，要么保证元素一直被列表引用着（`_collect_items` 里的 `blocks`）。
- 合法的 ZIP 如果缺 `[Content_Types].xml`，`Document()` 抛的是 `KeyError`；XML 损坏抛 `XMLSyntaxError`；不是 ZIP 抛 `BadZipFile`；不是文件抛 `PackageNotFoundError`。`open_docx` 把这些都转成中文的 `InvalidDocxError`。


## 识别规则（analyze 做什么）

`structure.json` 里每个块的 `index` 是它在正文（`w:body`）里是第几个**段落、表格或内容控件**，从 1 开始数（块之间的书签、批注范围标记不算块，见 build 第 4 步）；`kind` 是 `paragraph` 或 `table`（内容控件算 `paragraph`）；`text` 只给人看（公式、图片、对象用 `[公式]`、`[图]`、`[对象]` 标出，超过 60 个字截断），build 不用它；`sha256` 是源文件的。下面的规则**按这个顺序**判断，前面命中就不看后面。每条规则在 `tests/word_draft/test_analyzer.py` 里有测试。

**封面和题名页（可测试的规则）**

1. 先找**第一个可信的正文标题**：以「第N章」（N 是阿拉伯数字或中文数字）开头、不超过 80 字、不是「文字加页码」的目录行、不在 TOC 域里的段落。封面只在它**之前**找，找不到可信标题时在整篇里找。
2. 文档里第一个「标题块」之前的所有块（包括表格）都是封面，标 `discard`，置信度 0.9。「标题块」指去掉所有空白后文字**恰好**是 `摘要`、`中文摘要`、`ABSTRACT`（不分大小写）、`英文摘要`，或者是 `目录`、`图清单`、`表清单`、`图目录`、`表目录`、`插图目录`、`附表目录`、`插图清单`、`附表清单`、`图表目录` 之一的段落，并且它不在 TOC 域里（目录条目是「摘要 ……1」，去掉空白后不会恰好等于「摘要」）。**搜索到第一个可信的正文标题就停**：「第1章 绪论 / 本文结果 / 目录 / 第2章 方法」里，第 1 章不是封面，后面的「目录」是正文中间的一个目录标题。
3. 没有这样的标题块时，第一个可信的正文标题之前的块是封面，置信度只给 0.6，要人确认。
4. 两条都不命中，没有封面。
5. 题名页、声明页、授权页如果在摘要之前，也在这个范围里，一并丢掉；如果在文末，由下面的「旧声明页」规则丢掉。

**旧目录和图表清单**：遇到上面的 `目录`、`图清单` 等标题块，标题本身 `discard`（0.95），之后连续的块只要「像目录条目」就 `discard`（0.9）：段落样式名以 `toc `、`table of figures`、`目录` 开头；或者文字是「文字 + 制表符或点线或省略号 + 页码」（`TOC_LINE_RE`）；或者是空段落。遇到第一个不像目录条目的块（表格也算）就结束。另外，**TOC 域里的所有块**（从 `TOC …` 域的 begin 到匹配的 end，包括嵌套域）不管出现在哪里都 `discard`（0.9）；域没有结束时不按域处理，只给提示。正文最外层的内容控件如果是 Word 自带的「目录」或「封面」库（`docPartGallery` 为 Table of Contents、Cover Pages）也 `discard`；其他内容控件在 analyze 和 build 开头的 `preflight` 里就报错，要求用户先去掉控件。

**旧声明页**：标题块（去掉空白后）是 `独创性声明`、`学位论文授权使用声明`、`学位论文版权使用授权书`、`版权使用授权书` 的块 `discard`（0.9），之后的块（**表格也一样**：声明页上的签名表不是论文的表格）全部 `discard`，直到遇到「硬标题」或文末。旧目录和旧声明页的判断**在看块的类型之前**做。硬标题是：摘要、ABSTRACT、结论、参考文献、致谢、附录X、主要符号说明、「第N章」、套用了一级标题样式的段落。新的声明页由 `layout/declaration.py` 按配置生成。

**其余块**（括号里是置信度）：

| 顺序 | 规则 | 角色 |
|---|---|---|
| 1 | 空段落（没有文字、图片、对象、公式、脚注批注标记） | `discard`（0.95）；只含书签、批注范围、域边界（比如跨段域的结束符）的段落是 `body`（0.7），不丢，要人确认 |
| 2 | 只有图片、没有文字（`w:drawing`、`w:pict`，不含文本框；嵌入的非公式对象也算图片） | `figure`（0.9）；图文混排的段落是 `body`（0.5） |
| 3 | 只有公式（`m:oMath`、`m:oMathPara`、`ProgID` 为 `Equation.*`、含 `DSMT`、`MathType` 的 OLE 对象）加可选的编号 `(2-1)`、`（2-1）`、`(3)`、`(A-1)` | `equation`（有编号 0.95，没有 0.9）；单行两三格、含公式的表格是 `equation`（0.85） |
| 4 | 单独成行的「附录A」后面紧跟的短行（不超过 40 字、没有句末标点、不是编号标题） | `appendix_title`（0.85） |
| 5 | 固定标题（去掉空白后恰好匹配，不管套了什么样式）：`摘要`/`中文摘要`、`ABSTRACT`/`英文摘要` | `discard`（0.95）：标题按配置重新生成，所以旧标题不留 |
| 5 | `关键词：…`（有冒号，或在摘要段里）、`Keywords: …` | `keywords`、`keywords_en`（0.95） |
| 5 | `结论`（或「第N章 结论」）、`参考文献`、`致谢`、`附录A …`（**标题多长都行**，只要不超过 80 字、没有句末标点）、`主要符号说明` | `conclusion`、`references_heading`、`acknowledgement`、`appendix_heading`、`heading_1`（0.95）；符号表标题之后、下一个标题之前的**第一张表**是 `symbol_table`（0.9），标题和表之间可以有说明段，第二张表是普通 `table` |
| 6 | 在参考文献之后：`[n]` 开头；没有 `[n]` 但是 Word 自动编号；其他 | `reference_item`（0.95、0.85、0.7） |
| 7 | 编号写法（不超过 80 字、没有句末标点）：`第N章`、`N.N`、`N.N.N`。**没有标题样式时，`N.N`、`N.N.N` 只在接着已经数到的编号往下数时才可信**（第 1 章里已有 1.1，下一个是 1.2 才可信）：「1.5 倍提升」「3.5 倍的提升」是句子，不接编号。标题的字以数字开头（「1.3 3D模型」「1.4 4G 网络」）没有关系，接得上就是标题（0.9），接不上才降到 0.6 | `heading_1/2/3`：`第N章` 0.9；`N.N`、`N.N.N` 接得上 0.9，接不上 0.6；有标题样式且级别一致 0.97；**样式和编号冲突时以样式为准**（§6.1），置信度 0.7；接不上的行不改变已经数到的编号 |
| 7 | 只有标题样式或大纲级别 | `heading_N`（0.95）；4 级及以下按 `heading_3` 给 0.6；超过 80 字给 0.6 |
| 8 | `图N-N`、`表N-N` 开头，后面有空格，不超过 80 字且不以句号结尾；套用 Caption/题注/图题/表题 样式 | `figure_caption`、`table_caption`：**紧挨着它要说明的图（图题）或表（表题）才是 0.9**，旁边没有图、表的降到 0.7（「图1-2 给出了结果」是正文句子）；题注样式 0.95；没有空格的 0.7（不超过 40 字）或 0.5。「图1-1 表明方法有效。」这种句子不算 |
| 9 | 在摘要、ABSTRACT 段落里 | `abstract`、`abstract_en`（0.9） |
| 10 | `(1)`、`1)`、`①` 开头；Word 自动编号（`numPr`）；样式名以 `list` 开头 | `list_item`（0.9、0.85） |
| 11 | 字号、加粗（只给低置信度）：不超过 40 字、没有句末标点；字号 ≥ 16 磅 / ≥ 14 磅 / 全部加粗 | `heading_1`（0.5）、`heading_2`（0.5）、`heading_3`（0.4） |
| 12 | 其他 | `body`（0.9） |

标题里有引用标注时，`analyze` 只给提示（因为这时角色还可能被人改掉），`build` 才报错。

## 在副本上做的修改（build 做什么）

按这个顺序，对应设计文档 §6.1「在副本上做的修改」和 §7：

1. **只读源文件**：`refuse_overwrite` 先拒绝输出路径是源文件或 `structure.json`；`resolve_source` 核对 sha256；把源文件读进内存（`open_docx`：打不开或损坏就是中文报错，没有 traceback），得到副本。`preflight`：有修订（整个包里任何 XML 部件，页眉页脚也算）就停（`RevisionError`）；正文最外层有不能放回去的子节点（`w:altChunk` 等）或普通内容控件就停（`UnsupportedDocxError`）。再检查还有没有置信度低于 0.8 且没有确认的块（`BuildError`，列出来）。
2. **核对结构**：块数、每块是段落还是表格都要和初稿对得上；表格只能是 `table`、`symbol_table`、`equation`、`discard`，段落不能是 `table`、`symbol_table`。
3. **登记去向**：每个正文子节点都有去处。块之间的书签、批注范围标记跟着后面第一个保留的块走，文末的留在文末；`discard` 的块（旧封面、目录、声明页、标题「摘要」「ABSTRACT」、空段落）丢掉，里面有批注（开始、结束或引用）或脚注标记时给警告；跨块的域（目录、交叉引用）必须整段都保留或都丢弃，否则报错。标题（含附录标题）里有引用标注就报错，不写任何文件。三级标题前面没有二级标题（编号会是 1.0.1）报「缺少父级标题」。
4. **拆开正文**：摘要和 ABSTRACT 各是一段**区间**（从第一个属于它的块到最后一个，区间里的图、表、图题按原顺序留在里面）；其余的块按标题分成各章、参考文献、附录、致谢、符号表几组。一个一级标题只要在下一个标题之前有 `symbol_table`，就是符号表组的开头（说明段可以在表前，也可以在表后），组里的说明段、第二张表都按各自的角色输出。
5. **换样式表**：`layout.styles.build_styles` 写配置生成的整张样式表；初稿里配置没有定义的其他样式保留（去掉主题字体，`basedOn`、`next`、`link` 指向已删除样式的去掉）。同名的样式按名字对应到新样式（所以中文 Word 的 `a`、`1`、`a3` 也能对上）。`numbering.xml` 里的主题字体也清掉。删掉旧的页眉、页脚部件和 `stylesWithEffects`。
6. **逐块就地改**：见下表。
7. **脚注和尾注**：套一种段落样式和一种引用样式，清直接格式，引用标注设上标；`settings.xml` 里的 `footnotePr`、`endnotePr` 在重写设置后放回去（它们声明分隔符脚注）。批注部件不动。
8. **重建**：按配置的 `front_order`、`back_order` 放回各部分，插入生成的标题、目录域、可选的图表清单、声明页，每部分一节，用 `close_section` 写页眉、页脚、页码；`apply_settings` 重写设置。
8a. **每个部分都有存在性检查**：摘要（正文、关键词）、ABSTRACT（正文、关键词）、正文章节（`heading_1`）、结论（`conclusion`）、参考文献（`references_heading`）、致谢（`acknowledgement`）。默认缺了任何一个就报错，一条错误列出全部缺的；`--partial` 时逐项给一条 `[part]` 警告，没有的那一部分不写（附录和符号表是可选的，不检查）。analyze 也会为每个没识别到的部分打印提示。
9. **收尾**：每个保留的块必须恰好输出一次（否则报内部错误，不生成文件）；删掉不再被引用的图片、超链接、对象、模板关系；**先写到同目录下的临时文件，`selfcheck` 和 `verify_package` 都通过后才原子替换输出文件**，不通过时输出文件原样不动，也不留临时文件。

逐块的修改：

| 角色 | 做什么 |
|---|---|
| `heading_1/2/3` | 套 `Heading1/2/3`；在原文字里去掉手写编号（`第三章`、`第3章`、`一、`、`1.1`、`（一）`），写上程序按顺序生成的编号和两个空格；手写编号和顺序不一致时给警告；Word 自动编号（`numPr`，包括由原来的标题样式带来的）去掉 |
| `conclusion` | `Heading1`，文字是「第N章  结论」（N 按章顺序） |
| `references_heading`、`acknowledgement`、符号表标题 | `Heading1`，文字取配置里的标题；**在原来的文字范围里改**（书签、批注范围、超链接留在原处），不是删光再写 |
| `appendix_heading` | `Heading1`，文字是「附录A」；标题在同一段里时，**原来那个段落变成 `AppendixTitle` 段**（只切掉前面的「附录A」），新写一个「附录A」段放在前面，所以标题里的超链接、书签、批注不会丢；`appendix_title` 套 `AppendixTitle`；页眉右侧取标题文字（两种写法一样） |
| `body`、`list_item` | `ThesisBody`（附录里是 `ThesisAppendixBody`，表格后面的第一段是 `…AfterTable`，含行内公式、对象、图片的是 `…Math`）；`numPr` 保留（段落自己的，或原来的段落样式带来的：样式换掉了，列表要留下）；引用设上标 |
| `abstract`、`abstract_en` | `ThesisBody`，`numPr` 保留；不设引用上标（和 Markdown 路线一致） |
| `keywords`、`keywords_en` | `ThesisKeywords`；「关键词：」「Keywords:」这几个字加粗（书签、域在前面也找得到；原来写着 `b=0` 的也会真的变粗） |
| `figure` | `ThesisFigure`；图片不缩放，比版心宽或浮动时给警告 |
| `figure_caption`、`table_caption` | `FigureCaption`、`TableCaption`；手写编号不改；引用设上标 |
| `table` | 三线表（顶线底线 1.5 磅、表头线 0.75 磅，表格和每个单元格的边框都重写）、居中（浮动表格保留自己的定位，不加居中）、单元格段落套 `TableText`、表头行设 `tblHeader`（`trPr` 的子元素按 schema 顺序写）、去掉指向已换掉的表样式的 `tblStyle`；缩进、底纹、列宽、合并单元格、行上原有的 `cantSplit`、单元格内容都不动；文本框里的段落不碰；引用设上标；表头行数是推断出来的（超过初稿标记的行数）时给警告 |
| `equation` | 先验证里面真有公式，没有就报错。**结构确认是「一个公式节点、空白或制表符、一个编号」时**才重排：套 `ThesisEquation`，改成「制表符、公式、制表符、编号」，半角的 `(2-1)` 改全角，书签和批注范围留在原处；点号写法 `(2.1)` 不改，给警告；结构不符（有域、第二个公式、公式前有文字、有脚注标记）只套样式并给警告，段落原样保留。能估出宽度的 OMML 公式比 `equation.wide_threshold` 宽时，改成无边框三列表格（空、公式、编号）；MathType 等对象没法估宽度，汇总成一条警告请人核对。表格式的公式（一行、公式格、编号格）结构确认后去边框、套 `ThesisEquationCell`、`ThesisEquationNumber`，不符就不动并警告 |
| `reference_item` | `ThesisReference1/2/3`（按编号位数选悬挂缩进），文字是 `[n]`、制表符、正文；`[n]` 保留初稿写的数字，没有就按位置数 |
| `symbol_table` | 同 `table`；顺序保持初稿的，提醒用户核对。符号表标题后面的说明段、第二张表都按各自的角色原样输出 |

每个块的段落格式只留样式引用（和上面说的 `numPr`）；每个 run 只留加粗、斜体、下划线、上下标、隐藏文字，以及 `Hyperlink`、脚注引用、批注引用、`Strong`、`Emphasis` 这几种有语义的字符样式。手动分页符、`lastRenderedPageBreak` 去掉（每部分都由分节另起一页）。


## 设计文档没写、这份计划替你定了的事

下表每一行都是一个决定。有异议的，改完对应的位置再重跑测试就行。前四行是你在任务说明里已经定了的口径，列出来是为了让实现位置清楚。

| # | 决定 | 原因 | 在哪里 |
|---|---|---|---|
| 1 | 初稿里 Word 自动编号（`numPr`）的**标题**去掉 `numPr`，重新编号；正文列表（`body`、`list_item`、摘要段）的 `numPr` 保留。列表编号如果来自**段落样式**（样式换掉了），先解析出样式（含 `basedOn`）里的 `numPr`，写回成段落自己的 `numPr`；`numId=0`（关掉列表）不写回 | 你的口径；样式表要换，列表不能因此消失 | `docx_clean.clean_paragraph(keep_numbering=…)`、`replace_styles` |
| 2 | 原来的「目录」标题和 TOC 域整段丢弃，由程序重建 | 你的口径 | `docx_analyzer`（TOC 规则）、`layout/toc.py` |
| 3 | 文本框和形状里的文字不改格式，进警告列表；analyze 的提示里也列出 | 你的口径（设计 §12） | `docx_preflight.find_textboxes`、`from_docx` |
| 4 | 手写的公式编号 `(2-1)`、`(3)`、`(A-1)` 改成全角 `（2-1）`，编号不重新编号。**点号写法 `(2.1)` 能识别成编号，但不改写**（正文里的「式(2.1)」不会跟着变），给警告「编号格式与学校要求的（2-1）不同，请统一」 | 设计 §3.3 第 19 条要求全角；§6.1 要求不重新编号 | `docx_blocks.number_text`、`layout_equation` |
| 5 | 摘要、ABSTRACT 的标题段落标 `discard`，标题由配置重新生成；摘要正文标 `abstract`、`abstract_en` | §6 的角色清单里没有「摘要标题」这个角色，不新增角色；和 Markdown 路线一致（那里摘要也没有标题块） | `docx_analyzer._special`、`from_docx._Builder.abstract` |
| 6 | 封面规则：第一个摘要、ABSTRACT、目录类标题之前都是封面（0.9）；没有这样的标题时，第一个「第N章」之前是封面（0.6，要人确认） | 设计 §6.1 只说「识别出来标成 discard」，没给规则 | 上面「封面和题名页」，`test_analyzer.py` |
| 7 | 空段落（没有文字、图片、对象、公式）`discard`；只含书签、批注范围、域边界的段落是 `body`（0.7）要人确认，不丢；手动分页符去掉 | 排版靠段前段后距和分节，P2 也不插空段落；每一章另起一页由分节做；跨段域的结束符、被引用的书签在这样的段落里，丢了会破坏域或失去书签目标 | `docx_analyzer._paragraph`、`docx_clean.remove_page_breaks` |
| 8 | `index` 是 1 始的位置，数正文最外层的段落、表格、内容控件；内容控件的 `kind` 写 `paragraph` | §6 说「正文里第几个段落或表格」，没说 1 始还是 0 始，没说内容控件；Markdown 路线的行号是 1 始，保持一致 | `docx_reader.body_blocks` |
| 9 | 置信度低于 0.8 且没有 `confirmed` 的块，`build` 拒绝运行并把它们列出来（认可分析结果也要把 `confirmed` 设成 `true`） | §6「置信度低于 0.8 的段落要交给用户确认」，不拦住的话 agent 可以跳过确认 | `from_docx.build_from_docx` |
| 10 | `build` 新增 `--partial`：初稿只有部分章节（开题报告、一章草稿）时，缺摘要、ABSTRACT、正文章节、结论、参考文献、致谢只给警告（逐项一条）；默认缺了任何一个就报错，一条错误列出全部缺的 | 路线图的人工检查点允许用开题报告或一章草稿；没有这个开关就走不通。默认报错是为了防止「识别漏了摘要」被悄悄放过 | `from_docx._plan_parts`、`cli.py` |
| 11 | 样式按**名字**对应，不按 id；初稿里配置没有的样式保留（去掉主题字体） | §6.1「自定义的其他样式不删，但正文段落不再引用它们」；中文 Word 的样式 id 是 `a`、`1` | `docx_clean.replace_styles` |
| 12 | run 上只保留 `b, bCs, i, iCs, vanish, u, vertAlign` 和 5 类字符样式。**换样式之前先解析原稿的有效值**：被丢掉的字符样式（含 `basedOn`）带来的加粗、斜体、下划线、上下标写成直接格式；直接写的值压过样式的；显式的「不加粗」`b=0` 保留（段落样式可能是粗的）；`u=none`、`vertAlign=baseline` 当作没有 | 设计 §6.1 列的是加粗、斜体、下划线、上下标；隐藏文字属于内容（TC 域靠它）；这些是语义不是装饰，清掉会改变内容的意思 | `docx_clean.clean_run`、`replace_styles` |
| 13 | 脚注、尾注：套 `FootnoteText`，引用标记套 `FootnoteReference`，清直接格式，引用设上标；内容原位 | §3.2「脚注保留，统一格式」；§6.1「原样留在原位置」指内容和 rId | `docx_clean.clean_note_part` |
| 14 | 表格只改 §6.1 列的东西：三线表边框（表格和每个单元格）、居中、单元格段落样式、`tblHeader`（§7）；外加去掉指向已换掉的表样式的 `tblStyle`。**保留**浮动定位（浮动表格不加居中）、缩进、底纹、列宽、合并、行上原有的 `cantSplit`、文本框里的段落；`trPr`、`tcPr`、`tblPr` 的子元素按 schema 顺序写 | 设计 §6.1「只改边框、对齐、表内字号」；强行去掉浮动定位、条件底纹或加 `cantSplit` 会改变版面 | `docx_blocks.restyle_table` |
| 15 | 表头行数由表格结构推断：带 `tblHeader` 的前导行（至少 1 行）；最后一个表头行里有跨列单元格**并且**下一行的格子更多（那一行是子标题）时，下一行也是表头；表头里的纵向合并延伸到哪一行就算到哪一行；至少留 1 行表体。推断出来的行数比初稿标记的多时给警告 | `structure.json` 的块没有地方放表头行数（`Block` 不允许多余字段，加字段是改设计）；一行跨列的合计行不会被当成表头 | `docx_blocks.header_row_count` |
| 16 | 引用上标范围：正文、`list_item`、表格单元格（含符号表）、图题、表题、脚注、尾注；不处理摘要、关键词、参考文献条目、公式 | §3.3 第 28 条；摘要和 Markdown 路线一致不处理 | `from_docx._Builder.cite`、`_clean_notes` |
| 17 | 标题里有引用：`analyze` 只给提示，`build` 报错并列出位置，不写任何文件 | §6.1「报错提示，不自动改」；analyze 时角色还可能被人改掉 | `docx_analyzer._collect_notices`、`from_docx` |
| 18 | 公式识别：一个段落里只有一个公式节点（`m:oMath`、`m:oMathPara`、`ProgID` 是 `Equation.*`/含 `DSMT`/`MathType` 的 OLE 对象）加空白、制表符和一个 `(n)`、`（n）` 形式的编号（编号在公式后面）；其他 OLE 对象是图片。公式和文字混排的段落是正文，行距用「最小值」那个变体样式。`equation` 角色的块里必须真有公式，没有就报错 | 设计 §7 | `docx_reader.formula_children`、`docx_blocks.equation_parts` |
| 19 | 公式段落**确认结构后才重排**；结构不符（有域、第二个公式、公式前有文字、有脚注标记、编号在公式前）只套样式，给警告，段落原样保留。公式表格同样先校验（一行、两三格、公式在编号格之外、编号格里只有纯文字） | 不能为了统一格式破坏内容或锚点 | `docx_blocks.layout_equation`、`restyle_equation_table` |
| 20 | 参考文献编号保留初稿写的 `[n]`（正文里的引用指向它），顺序对不上时给警告；Word 自动编号的条目按位置给 `[n]` | 重排编号会让正文引用对不上，这是 check（P4）要报的内容 | `docx_blocks.format_reference` |
| 21 | 图片不缩放，比版心宽（只量 `wp:inline`，不量文本框）或浮动时给警告 | 设计 §6.1「原样留在原位置」；Markdown 路线是生成时缩放 | `docx_blocks.wide_pictures`、`floating_pictures` |
| 22 | 附录：「附录A 标题」在一个段落里时，**原段落变成 `AppendixTitle`（切掉前面的「附录A」）**，另写一个「附录A」段；「附录A」单独一行、标题在下一行（`appendix_title`）也行，页眉取标题；附录、致谢下面出现二、三级标题时报错；附录标题里有引用也报错 | 和 Markdown 路线一致；整段删掉重写会丢标题里的超链接、书签、批注 | `from_docx._Builder.appendix`、`docx_blocks.split_appendix_title` |
| 23 | 主要符号说明表保持初稿的行顺序，给警告提醒按英文字母排序 | 「不改单元格内容」，单元格里可能是公式，没法可靠排序 | `from_docx._Builder.symbols` |
| 24 | 批注只提示「批注会保留在副本里」：analyze 打印提示，build 的警告列表里有一条 `[comment]` | §6.1 | `docx_preflight.preflight` |
| 25 | `analyze` 对标题级别 4 及以下给 `heading_3`、置信度 0.6 | 配置只支持三级标题 | `docx_analyzer._heading` |
| 26 | `build` 不动原文件，输出不能是源文件或 `structure.json`（沿用 `refuse_overwrite`）；**先写到同目录的临时文件，自检和包检查通过后才原子替换**，不通过时输出文件原样不动、不留临时文件、`DocxBuildResult.written` 是 `False` | §2「原文件永远不改」；P2 的 `save_document` 直接覆盖目标，检查失败时坏副本已经落盘 | `from_docx._save_checked` |
| 27 | 已知的误判：以「数字.数字」开头、没有句末标点、不超过 80 字的短行（比如单独一行「3.5 倍的提升」）会被认成二级标题，置信度 0.9，不会被拦下来确认；这种情况要靠人工检查点的 E1 项发现 | 用真实论文跑通以后再决定要不要降低这类行的置信度 | `docx_analyzer._heading` |
| 28 | 再次处理 build 的输出（输出当初稿）是可以的，不需要人工确认 | 用户改完输出又想重排时不会卡住（`test_formatting_the_output_again_…`） | analyze 规则 4（单独成行的「附录A」）、`test_build_docx.py` |
| 29 | 每个正文子节点都有去处：块之间的书签、批注范围标记跟着后面第一个保留的块走；正文最外层的 `w:altChunk`、`w:customXml` 等在 `preflight` 里报错；跨块的域必须整段保留或整段丢弃；每个保留的块必须**恰好输出一次**，否则报内部错误、不生成文件 | 不能静默丢内容 | `docx_preflight.check_body`、`from_docx._collect_items`、`_check_fields` |
| 30 | 摘要、ABSTRACT 是**区间**：从第一个属于它的块（正文或关键词）到最后一个，区间里的图、表、图题、公式按原顺序留在里面；两个区间交错时报错 | 摘要里有图表时不能被归到别处，也不能让首章前的块「没有标题」 | `from_docx._split_front`、`_Builder.abstract` |
| 31 | 主要符号说明：标题后面的说明段、第二张表都属于这一组，各按自己的角色输出；只选了 `figures` 而没选 `symbols` 时整组省略并给警告（列出起始块）。人工命令里的 `--lists` 要把 structure.json 里已有的清单一起带上（计划里给了拼法） | 不能只输出第一张表 | `from_docx._group`、`_Builder.symbols` |
| 32 | 修订检查扫整个包的所有 `.xml` 部件（页眉页脚、customXml 也算），解析失败报错不跳过；`w:sdt` 和 `w:altChunk` 一样在 `preflight` 里拒绝（analyze 和 build 开头都做） | §6.1「有修订就停」；跳过损坏的部件会漏掉里面的修订 | `docx_preflight` |
| 33 | 编号写法只是弱证据：没有标题样式的 `N.N`、`N.N.N` 只在接着已数到的编号往下数时给 0.9，否则 0.6；图题、表题的模式只在紧挨着对应的图、表时给 0.9，否则 0.7；样式和编号冲突时以样式为准（0.7）；三级标题前面没有二级标题时 build 报「缺少父级标题」 | 「1.5 倍提升」「图1-1 给出了结果」是正文句子，不能以 0.9 通过 | `docx_analyzer._heading`、`_check_captions`、`from_docx._heading_labels` |
| 34 | 固定标题名覆盖标题样式：整行文字恰好是「参考文献」「结论」「致谢」「摘要」…时，套了一级标题样式也是 `references_heading` 等，不是 `heading_1` | 这几个标题在 profile 里有专门的格式和位置；§6.1 的「样式优先」对它们是例外，注释和测试里写明 | `docx_analyzer._special`、`test_a_fixed_title_beats_the_style_but_a_style_beats_a_number` |
| 35 | 改文字都在原范围里改：固定标题用 `replace_text`（第一段文字换成新词，其余清空，节点不动），标题编号只删手写编号再在最前面插一个 run，附录标题见 22；不再「删光段落内容再重写」 | 书签、批注范围、超链接、域结果跟着文字走 | `docx_text.replace_text`、`docx_blocks.retitle` |
| 36 | 引用上标按**文本节点**拆 run：一个 run 里可以混着 `w:tab`、`w:br`、`w:fldChar`、`w:drawing`、脚注或批注引用，拆开后这些子节点的顺序和个数不变；匹配不跨换行、制表符、域边界、图片、注释标记，书签不算边界；已经是上标的不拆 | 只拆「恰好有一个 `w:t`」的 run 会漏掉混合 run | `docx_text.segments`、`docx_citations` |
| 37 | 文字对账是一个有退出码的命令：`python -m thesis_format.build.docx_audit structure.json 副本.docx`，按输出顺序核对段落和表格单元格，有差异退出码 1 | 只数 `Counter` 看不出段落互换；人工清单里要用 | `build/docx_audit.py` |
| 38 | 标题的新编号写在**原书签范围里面**：手写编号删掉以后，新编号 run 放在第一段文字的前面（书签起点、批注范围起点的后面），所以目录项、REF 域指向的书签仍然包住完整的标题（编号在内） | 否则书签只覆盖标题正文，更新域后显示内容变了 | `docx_text.insert_text_before_first_text`、`docx_blocks.renumber_heading` |
| 39 | 表格式的公式要求**公式节点总数恰好一个**（不是「含公式的段落数」）；宽公式改三列表格时，编号的点号警告随结果一起返回 | 一个段落里两个公式不能被当成「公式加编号」重排 | `docx_blocks.restyle_equation_table`、`wide_equation_table` |
| 40 | 符号表组的定义：一级标题之后、下一个标题之前出现 `symbol_table`，就是符号表组；说明段在表前、表后都归这一组；标题之后的第一张表是 `symbol_table`，之后的表是普通表 | 说明段在表前时不能让标题变成「第N章 主要符号说明」 | `docx_analyzer._table`、`from_docx._starts_symbols` |
| 41 | 包检查里的批注和脚注、尾注引用在**所有 Word 部件**里查（正文、页眉、页脚、脚注、尾注、批注），批注范围成对也是逐部件查 | 引用可能出现在正文以外的部件 | `docx_package._check_anchors` |
| 42 | 文字对账的输出写明覆盖范围：覆盖段落文字（正文、列表项、摘要、关键词、图题、表题）和表格单元格文字；不覆盖图片、公式、对象、书签、批注范围、超链接、脚注（包检查负责，人工核对） | 「一致」不能被读成「内容完全一致」 | `docx_audit.COVERAGE` |

## 设计文档里的矛盾和做不到的地方

计划没有修改设计文档，下面这些留给你决定要不要改文档：

1. **角色清单里没有「摘要标题」「ABSTRACT 标题」「目录标题」这几种段落的角色。** §6 的 `role` 取值里，`conclusion`、`acknowledgement` 是标题段落本身，而 `abstract` 在 Markdown 路线里是摘要正文。计划把这几个标题标 `discard`（上表第 5 行）。如果想让 structure.json 里看起来更自然，要在 §6 里加 `abstract_heading` 一类的角色。
2. **§3.3 第 17 条「复制原文件，在副本上改」和实现不完全一样。** 实现是内存副本，python-docx 会重新序列化 `document.xml`、`styles.xml`、`settings.xml`、`numbering.xml`、`comments.xml`，其他部件原样写回（研究结论第 1 条）。语义上等价，字节上不同。
3. **§6.1 的「引用只在正文、表题、图题里设上标」和 §3.3 第 28 条的「正文、表格、图表题、脚注里一律设成上标」不一致。** 计划取第 28 条（后来定的）。§6.1 的这句应该改。
4. **§6.1 说表格「只改边框、对齐方式和表内字号」，但 §7 要求 `tblHeader`，实现上还要去掉 `tblStyle`（换样式表后它指向不存在的样式）。** 上表第 14 行列了全部改动，其余属性（浮动定位、缩进、底纹、`cantSplit`）都保留，§6.1 的那句只需要加上这两项。
5. **§7「公式宽度超过半个版心时改用三列表格」只能做一半。** Markdown 路线靠 LaTeX 估算宽度；初稿里的 OMML 公式按符号数估宽度，超过阈值就改成三列表格（已实现）；MathType 等公式对象没有可估算的文字，宽度未知，build 汇总成一条「需人工核对」的警告。初稿里本来就用三列表格排版的公式（Word 常见）会被认出来，结构确认后去掉边框并套公式单元格样式。
6. **§6 的 `structure.json` 没有地方记录表格的表头行数**（`Block` 不允许多余字段），所以表头行数由 build 从表格结构推断（上表第 15 行）。如果推断不准，要在 §6 里给表格块加一个字段。
7. **§6.1 的识别优先级（先看标题样式，再看固定标题名）和「摘要、参考文献、致谢这几个固定标题」的需要有冲突。** 套了一级标题样式的「参考文献」应该是 `references_heading`，不是 `heading_1`。实现里固定标题名只在**整行文字恰好等于**标题名时覆盖样式（上表第 34 行），其余情况仍然样式优先。文档里可以把这一点写明白。
8. **「有批注时只提示批注会保留」没有对应的输出位置。** build 的 `BuildResult` 只有警告列表，所以这条提示在 build 里显示成 `警告 [comment] …`（stderr）。如果要区分提示和警告，要给 `BuildResult` 加一个字段（P2 的数据结构，这份计划不动）。
9. **本机做不到的**：Word 和 WPS 里的渲染效果、真实 MathType 对象、WPS 里 `TC` 域和 `updateFields` 的逐项表现（P2 的检查只是整体确认，没有逐项回报）。全部放在最后的人工检查里。

## 文件结构

```
src/thesis_format/
  analyze/
    docx_patterns.py     手写初稿里的编号、固定标题、图表题、引用的文字模式，中文数字转换
    docx_reader.py       读正文的工具：块、段落文字、样式索引、公式节点、可见内容
    docx_preflight.py    开始前的检查：打开 .docx（损坏转中文报错）、修订（报错）、不能放回去的正文子节点和内容控件（报错）、批注（提示）、文本框（列出）
    docx_analyzer.py     给每个块标角色和置信度，写 structure.json
  build/
    docx_text.py         就地改段落文字（删一段、原范围内替换、按文本节点拆 run、加粗）
    docx_citations.py    引用标注设上标（先拼文本再匹配，再按文本节点拆 run）
    docx_clean.py        换样式表、清段落和 run 的直接格式、脚注尾注
    docx_package.py      删旧页眉页脚部件、删不用的关系、全部关系文件、内容类型和锚点的一致性检查
    docx_blocks.py       标题、参考文献、关键词、公式（含宽公式的三列表格）、表格、图片的就地排版
    from_docx.py         把以上串起来：登记去向、拆开、排、放回、分节、先写临时文件再替换
    docx_audit.py        文字对账：按输出顺序核对段落和单元格，有差异退出码 1
  cli.py                 （改）analyze 认 .docx，build 按 structure.json 的源文件类型分派，--partial
tests/
  test_cli_analyze.py    （改）那条「Word 还不支持」的测试换成两条新的
  word_draft/
    docx_samples.py      用代码生成的 Word 初稿样本：合规样本和 15 种变体（10 种带一个问题，5 种是不能丢内容的结构）
    conftest.py          样本和整套流程的 fixture
    test_samples.py  test_reader_and_patterns.py  test_preflight.py  test_analyzer.py
    test_text_and_citations.py  test_clean.py  test_package.py  test_blocks.py
    test_build_docx.py  test_problem_drafts.py  test_audit.py  test_cli_docx.py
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
| 其他 | 封面（带分节符、旧页眉页脚）、旧目录（TOC 域加带 `PAGEREF` 的超链接条目，条目指向标题里真实的 `_Toc` 书签）、分页符、旧声明页、一条 Word 自动编号的标题、一条自动编号的列表项、一个自定义样式「我的正文」、一个**有关系但正文没引用**的 `vmlDrawing` 部件（它不是孤儿：有关系指向它，所以必须保留；真正的孤儿部件另有一个测试证明保存时会被丢掉） |

**变体**（`make_compliant_draft(path, png, problem=名字)`，每份只改一处，其余和合规样本完全一样）。前 10 种各带一个已知问题，后 5 种是「不能丢内容」或「必须拒绝」的结构：

| 名字 | 改了什么 | 期望 |
|---|---|---|
| `heading_citation` | 标题 `1.1 研究背景[1]` 里有引用 | build 报错，列出位置，不写文件 |
| `revisions` | 一处插入、一处删除 | analyze 和 build 都报错，列出数量 |
| `duplicate_figure` | 两张图都叫 `图1-1` | build 不报错，编号原样保留（留给 P4 的 check 报） |
| `unsupported_sdt` | 正文最外层有一个普通内容控件 | `preflight` 报错，要求先去掉控件 |
| `no_abstract` | 没有摘要、ABSTRACT 和关键词 | build 报错，加 `--partial` 后只给警告 |
| `heading_in_appendix` | 附录下面有一个二级标题 | build 报错 |
| `textbox` | 一个带文字的文本框（含 `mc:Fallback` 副本） | 警告一条，框里的文字和格式不动，也不被当成图片 |
| `wide_picture` | 一张 200 mm 宽的图 | 警告一条，图片不缩放 |
| `reference_gap` | 参考文献写成 `[1][2][4]` | 警告一条，编号保留 |
| `chapter_number_mismatch` | 第二章写成「第三章」 | 重新编号为第2章，警告一条 |
| `body_markers` | 一个段落前后有正文最外层的书签起止标记 | 标记留在这个段落前后 |
| `anchor_paragraph` | 一个只含书签的段落 | 识别成 `body`（0.7）要人确认，确认后保留 |
| `alt_chunk` | 正文最外层有 `w:altChunk` | analyze 报错，写明是第几个子节点，不写文件 |
| `symbols_with_note` | 「主要符号说明」标题、符号表、一行说明、第二张表 | 四个块各输出一次 |
| `figure_in_abstract` | 摘要正文和关键词之间有一张图和图题 | 它们留在摘要里，顺序不变 |

样本 XML 的元素顺序是合法的：测试用 `OOXML_XSD_DIR` 的 `wml.xsd` 校验样本的正文、脚注、批注（文本框样本除外），所以以后任何失败都不是样本写得不合法造成的。

`conftest.py` 里有这些 fixture：`png`（会话级，用 P2 的 `write_png` 生成 PNG）、`make_draft`（在 `tmp_path` 里写一份样本）、`run_source`、`run_draft`（分析、确认低置信度块、build）、`analyzed_draft`、`built_draft`（会话级，只做一次）、`wml_schema`（会话级，编译一次 `wml.xsd`，没有 `OOXML_XSD_DIR` 时跳过用它的测试）。`conftest.py` 里引用 analyze 和 build 的地方都在函数里才导入，这样前面的任务里没有这些模块时，conftest 也能加载。

分析之后用户会改 `structure.json`：把低置信度的块的 `role` 改对，`confirmed` 设为 `true`。合规样本里只有一个块需要这样处理，就是「实验设置」（一行只靠加粗和字号的标题，分析给 `heading_2`、0.5）。`conftest.confirm()` 按**文字**给出要确认的块和它们的角色，并且断言需要确认的块**恰好**就是列出的这些（每个文字一个）：多出来的、少掉的都会让测试失败，不会被顺手确认掉。

**Files:**
- Create: `tests/word_draft/docx_samples.py`
- Create: `tests/word_draft/conftest.py`
- Create: `tests/word_draft/test_samples.py`
- Test: `tests/word_draft/test_samples.py`

- [ ] **Step 1: 确认 P2 的接口和基线可用**

计划不要求仓库停在某个固定提交，要的是：P3 用到的 P2 接口都在，P2 自己的测试都通过。下面几条都不应该报错：

Run（在仓库根目录）：

```bash
git status --short
uv sync
uv run python - <<'EOF'
from thesis_format.build.from_markdown import BuildResult
from thesis_format.build.selfcheck import selfcheck
from thesis_format.build.numbering import is_symbol_heading
from thesis_format.errors import BuildError, refuse_overwrite
from thesis_format.report import BuildWarning
from thesis_format.structure import Block, Structure, load_structure, resolve_source, save_structure
from thesis_format.layout.styles import EQUATION_GAP_ID, HYPERLINK_ID, STYLE_IDS, build_styles, reference_style_id, style_id, text_style_id
from thesis_format.layout.sections import SectionPlan, close_section
from thesis_format.layout.toc import add_list, add_toc
from thesis_format.layout.declaration import add_declaration
from thesis_format.layout.settings import apply_settings
from thesis_format.layout.tables import _boundaries, _edge
from thesis_format.layout.equations import _cell, _no_border_table
from thesis_format.layout.citations import CITATION_RE, split_citations
from thesis_format.layout.footnotes import _AFTER_FOOTNOTE_PR
from thesis_format.layout.package import save_document
from thesis_format.layout.xmlutil import append_to_body, el, new_paragraph, tab_run, text_run
from thesis_format.profile import load_profile
print("P2 接口齐全")
EOF
uv run pytest -q
```

Expected: `git status --short` 没有输出（或者只有你自己知道的改动）；打印 `P2 接口齐全`；pytest 没有失败（写计划时是 `471 passed, 1 skipped`）。接口导入失败，说明 P2 的实现和这份计划的假设不一致，先弄清楚差异，不要在计划里绕过去。

- [ ] **Step 2: 写失败的测试**

`test_samples.py` 先写，它规定样本生成器要有什么。

```python path=tests/word_draft/test_samples.py
"""The generated drafts really contain what the other tests rely on."""
import zipfile

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx_samples import PROBLEMS, make_compliant_draft
from lxml import etree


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
                   "TOC \\o", "PAGEREF", "<w:commentReference", "<w:footnoteReference", "<w:drawing>", 'w:br w:type="page"',
                   '<w:bookmarkStart w:id="11" w:name="_Toc1"/>'):
        assert marker in xml, marker
    assert xml.count("<m:oMath>") == 3 and "w:ins " not in xml and "w:del " not in xml


def test_the_compliant_draft_has_no_tracked_changes_and_an_inline_picture(make_draft):
    path = make_draft()
    xml = part(path, "word/document.xml")
    assert "<wp:inline" in xml and "<wp:anchor" not in xml and "txbxContent" not in xml


def test_the_vml_part_is_related_but_nothing_in_the_body_uses_it(make_draft):
    """Not an orphan: it is reachable through a relationship, so it must survive; the body has no reference to it."""
    path = make_draft()
    rels = part(path, "word/_rels/document.xml.rels")
    assert 'Target="drawings/vmlDrawing1.vml"' in rels and "vmlDrawing1" not in part(path, "word/document.xml")


def test_a_part_without_any_relationship_is_not_written_at_all(tmp_path):
    doc = Document()
    Part(PackURI("/word/orphan.bin"), "application/octet-stream", b"x", doc.part.package)
    doc.save(str(tmp_path / "o.docx"))
    assert "word/orphan.bin" not in zipfile.ZipFile(tmp_path / "o.docx").namelist()
    doc = Document()
    related = Part(PackURI("/word/related.bin"), "application/octet-stream", b"x", doc.part.package)
    doc.part.relate_to(related, RT.OLE_OBJECT)
    doc.save(str(tmp_path / "r.docx"))
    assert "word/related.bin" in zipfile.ZipFile(tmp_path / "r.docx").namelist()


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
    ("body_markers", 'w:name="loose"'),
    ("anchor_paragraph", 'w:name="anchor_only"'),
    ("alt_chunk", "<w:altChunk"),
    ("symbols_with_note", "表中单位均为国际单位。"),
    ("figure_in_abstract", "图1-1 摘要里的图"),
    ("symbols_note_first", "下表按英文字母排列。"),
    ("heading_digit_title", "1.3 3D模型"),
])
def test_each_problem_draft_carries_its_one_problem(make_draft, problem, marker):
    assert marker in part(make_draft(problem), "word/document.xml")
    assert marker not in part(make_draft(None, name="plain.docx"), "word/document.xml")


def test_the_draft_without_references_has_no_references_title_or_entries(make_draft):
    xml = part(make_draft("no_references"), "word/document.xml")
    assert "参考文献" not in xml and "[1] 张三" not in xml and "致  谢" in xml


def test_the_draft_without_an_abstract_has_no_abstract_titles(make_draft):
    xml = part(make_draft("no_abstract"), "word/document.xml")
    assert "摘  要" not in xml and "ABSTRACT" not in xml and "第1章 绪论" in xml


def test_every_listed_problem_has_a_test_above():
    assert set(PROBLEMS) == {"heading_citation", "revisions", "duplicate_figure", "unsupported_sdt", "no_abstract",
                             "heading_in_appendix", "textbox", "wide_picture", "reference_gap", "chapter_number_mismatch",
                             "body_markers", "anchor_paragraph", "alt_chunk", "symbols_with_note", "figure_in_abstract",
                             "no_references", "symbols_note_first", "heading_digit_title"}


def test_an_unknown_problem_name_is_refused(tmp_path, png):
    with pytest.raises(AssertionError):
        make_compliant_draft(tmp_path / "x.docx", png, problem="nonsense")


@pytest.mark.parametrize("problem", [None, "heading_citation", "symbols_with_note", "figure_in_abstract", "body_markers"])
def test_the_body_and_the_notes_of_the_samples_are_schema_valid_too(make_draft, wml_schema, problem):
    """The element order of the hand-written XML is legal, so a failure later is not the sample's fault.

    (The text box sample is left out: ``mc:AlternateContent`` is resolved by Word before validation.)
    """
    schema = wml_schema
    path = make_draft(problem)
    for name in ("word/document.xml", "word/footnotes.xml", "word/comments.xml"):
        root = etree.fromstring(zipfile.ZipFile(path).read(name))
        for element in root.iter():
            element.attrib.pop("{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable", None)
        assert schema.validate(root), (name, [e.message[:200] for e in list(schema.error_log)[:3]])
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


def bookmarked(text: str, bookmark_id: int, name: str, *, messy: bool = False) -> list[str]:
    """Runs for ``text`` surrounded by a bookmark (the target of a contents entry)."""
    return [f'<w:bookmarkStart w:id="{bookmark_id}" w:name="{name}"/>', run(text, messy=messy), f'<w:bookmarkEnd w:id="{bookmark_id}"/>']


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


#: variants of the compliant draft: the first ten carry one known problem; the last five are structures that must
#: not lose anything (loose bookmarks, a paragraph that only holds an anchor, a symbol list with a note and a second
#: table, a picture inside the abstract) or must be refused (a body-level ``w:altChunk``)
PROBLEMS = ("heading_citation", "revisions", "duplicate_figure", "unsupported_sdt", "no_abstract", "heading_in_appendix",
            "textbox", "wide_picture", "reference_gap", "chapter_number_mismatch",
            "body_markers", "anchor_paragraph", "alt_chunk", "symbols_with_note", "figure_in_abstract", "no_references",
            "symbols_note_first", "heading_digit_title")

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


def _small_table(*rows: list[str]) -> str:
    def cell(text):
        return f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>{esc(text)}</w:t></w:r></w:p></w:tc>'

    grid = "".join('<w:gridCol w:w="2000"/>' for _ in rows[0])
    body = "".join(f"<w:tr>{''.join(cell(c) for c in row)}</w:tr>" for row in rows)
    return f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid>{body}</w:tbl>'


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
        if problem == "figure_in_abstract":
            inside = doc.add_paragraph()
            inside.add_run().add_picture(str(png), width=Mm(40))
            append_xml(doc, para("图1-1 摘要里的图", ppr=centre))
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

    if problem == "symbols_note_first":
        append_xml(doc, para("主要符号说明", ppr=centre) + para("下表按英文字母排列。") + _small_table(["符号", "含义", "单位"], ["N", "样本数", "个"]))
    if problem == "symbols_with_note":
        append_xml(doc, para("主要符号说明", ppr=centre) + _small_table(["符号", "含义", "单位"], ["N", "样本数", "个"])
                   + para("表中单位均为国际单位。") + _small_table(["符号", "含义"], ["R", "召回率"]))

    # chapter 1
    append_xml(doc, para(bookmarked("第1章 绪论", 11, "_Toc1"), style="Heading1", messy=False))
    heading = "1.1 研究背景[1]" if problem == "heading_citation" else "1.1 研究背景"
    append_xml(doc, para(bookmarked(heading, 12, "_Toc2", messy=True), ppr=MESSY_PPR))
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
    if problem == "body_markers":
        append_xml(doc, '<w:bookmarkStart w:id="20" w:name="loose"/>' + para("现有方法大致分为两类。")
                   + '<w:bookmarkEnd w:id="20"/>')
    else:
        append_xml(doc, para("现有方法大致分为两类。"))
    if problem == "heading_digit_title":  # a heading whose words begin with a digit, and a sentence that looks like one
        append_xml(doc, para("1.3 3D模型", ppr=MESSY_PPR) + para("1.5 倍提升", ppr=MESSY_PPR))
    if problem == "anchor_paragraph":
        append_xml(doc, '<w:p><w:bookmarkStart w:id="21" w:name="anchor_only"/><w:bookmarkEnd w:id="21"/></w:p>')
    if problem == "alt_chunk":
        append_xml(doc, '<w:altChunk r:id="rId99"/>')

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
    chapter_2 = "第三章 方法设计" if problem == "chapter_number_mismatch" else "第二章 方法设计"
    append_xml(doc, para(bookmarked(chapter_2, 13, "_Toc3", messy=True), ppr=MESSY_PPR))
    append_xml(doc, para("2.1 网络结构", style="Heading2", messy=False))
    append_xml(doc, para("网络由骨干、颈部和检测头三部分组成。"))
    append_xml(doc, para([run("实验设置", b=True)], ppr=centre))
    append_xml(doc, para("实验在单张显卡上完成。"))

    # conclusion, references, appendix, acknowledgement
    append_xml(doc, para("结论", style="Heading1", messy=False) + para("本文完成了缺陷检测方法的研究。"))
    if problem != "no_references":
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
import os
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
    """What the user does after analyze: give the low-confidence blocks their role and mark them confirmed.

    ``edits`` maps the text of each low-confidence block to its role. The blocks that need review must be
    *exactly* the ones listed (each text once): a block that was not expected, or one that is missing, fails here
    instead of being confirmed by accident.
    """
    data = json.loads(structure_path.read_text(encoding="utf-8"))
    low = [b for b in data["blocks"] if b["confidence"] < 0.8 and not b["confirmed"]]
    assert sorted(b["text"] for b in low) == sorted(edits), [(b["index"], b["text"], b["confidence"]) for b in low]
    for block in low:
        block["role"], block["confirmed"] = edits[block["text"]], True
    structure_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def analyze_confirm_build(source: Path, work: Path, lists=None, partial: bool = False, edits=None) -> Run:
    from thesis_format.analyze.docx_analyzer import analyze_docx
    from thesis_format.build.from_docx import build_from_docx
    from thesis_format.profile import load_profile

    structure = work / "structure.json"
    analysis = analyze_docx(source, structure)
    confirm(structure, CONFIRMED if edits is None else edits)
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
    """``run_source(path, lists=None, partial=False, edits=None)``: analyze a draft, confirm the low-confidence blocks
    (``edits``, by default the font heading of the compliant draft), build."""

    def run(source: Path, lists=None, partial: bool = False, edits=None) -> Run:
        return analyze_confirm_build(source, tmp_path, lists, partial, edits)

    return run


@pytest.fixture()
def run_draft(make_draft, run_source):
    """``run_draft(problem=None, lists=None, partial=False, edits=None)``: make the sample draft, then analyze, confirm and build it."""

    def run(problem: str | None = None, lists=None, partial: bool = False, edits=None) -> Run:
        return run_source(make_draft(problem), lists, partial, edits)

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


@pytest.fixture(scope="session")
def wml_schema():
    """The ECMA-376 Transitional schema of WordprocessingML, compiled once (set ``OOXML_XSD_DIR``; the tests skip without it)."""
    from lxml import etree

    folder = os.environ.get("OOXML_XSD_DIR", "")
    if not (folder and (Path(folder) / "wml.xsd").is_file()):
        pytest.skip("set OOXML_XSD_DIR to a folder with the ECMA-376 Transitional wml.xsd")
    return etree.XMLSchema(etree.parse(str(Path(folder) / "wml.xsd")))
```

- [ ] **Step 5: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_samples.py -q`
Expected: `24 passed, 5 skipped`（跳过的是需要 `OOXML_XSD_DIR` 的样本 schema 校验）。

Run: `OOXML_XSD_DIR=$(cat <临时目录>/p1_xsd_dir) uv run pytest tests/word_draft/test_samples.py -q`
Expected: `29 passed`：样本的元素顺序都合法。`<临时目录>/p1_xsd_dir` 是 P1 记录的 XSD 目录，换了机器就改成实际路径。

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
- `formula_children(p)`：段落直接子节点里的公式（`m:oMath`、`m:oMathPara`、`ProgID` 是 `Equation.*`、含 `DSMT` 或 `MathType` 的 OLE 对象）。给人看的 `marks` 文字里，公式对象是 `[公式]`、其他对象是 `[对象]`、文本框是 `[文本框]`（它不是图片）、图片是 `[图]`；一个显示公式（`m:oMathPara`，空的也算）只记一次。
- `has_visible_content(p)`：有文字、图片、对象、公式、脚注批注标记、文本框的段落，不算空段落；文本框**里面**的东西不算段落自己的。`has_anchor(p)`：有书签、批注范围、域边界的段落。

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
    assert para_text(box) == "" and para_text(box, marks=True) == "[文本框]"  # the fallback copy is not counted twice, and a box is no picture


def test_marks_show_formulas_pictures_and_objects():
    equation = '<w:r><w:object><o:OLEObject ProgID="Equation.DSMT4"/></w:object></w:r>'
    visio = '<w:r><w:object><o:OLEObject ProgID="Visio.Drawing.15"/></w:object></w:r>'
    p = paragraph(f'<w:p><w:r><w:t>a</w:t></w:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>{equation}{visio}<w:r><w:drawing/></w:r></w:p>')
    assert para_text(p) == "a"
    assert para_text(p, marks=True) == "a[公式][公式][对象][图]"  # an equation object is a formula, another object is an object


def test_a_display_formula_counts_once_even_when_it_is_empty():
    assert para_text(paragraph("<w:p><m:oMathPara/></w:p>"), marks=True) == "[公式]"
    assert para_text(paragraph("<w:p><m:oMathPara><m:oMath/><m:oMath/></m:oMathPara></w:p>"), marks=True) == "[公式]"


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


def test_a_picture_inside_a_text_box_does_not_make_the_paragraph_visible_but_the_box_does():
    from thesis_format.analyze.docx_reader import has_anchor

    inside_only = paragraph("<w:p><w:txbxContent><w:p><w:r><w:drawing/></w:r></w:p></w:txbxContent></w:p>")
    assert not has_visible_content(inside_only)
    assert has_visible_content(paragraph(_TEXTBOX))
    assert has_anchor(paragraph('<w:p><w:bookmarkStart w:id="1" w:name="b"/></w:p>')) and not has_anchor(paragraph("<w:p><w:r><w:t>x</w:t></w:r></w:p>"))
    assert has_anchor(paragraph('<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'))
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
#: direct children of ``w:body`` that are no block but must survive: they only mark a place or a range
BODY_MARKER_TAGS = tuple(W + t for t in ("bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd",
                                         "proofErr", "permStart", "permEnd"))
#: galleries of content controls that hold a generated page (the build writes its own)
DISCARDABLE_GALLERIES = {"table of contents", "cover pages"}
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
        elif tag in (M + "oMath", M + "oMathPara"):
            if marks:
                yield child, "[公式]"  # a display formula counts once, empty or not
        elif tag in (W + "drawing", W + "pict"):
            if marks:
                yield child, "[文本框]" if is_text_box(child) else "[图]"
        elif tag == W + "object":
            if marks:
                yield child, "[公式]" if is_formula_object(child) else "[对象]"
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


def is_text_box(node: etree._Element) -> bool:
    """A ``w:drawing`` or ``w:pict`` that holds a text box (or a shape with text), not a picture."""
    return next(node.iter(W + "txbxContent"), None) is not None


def has_visible_content(p: etree._Element) -> bool:
    """Text, a picture, an object, a formula or a note/comment mark: the paragraph is not just blank.

    Things inside a text box do not count; the text box itself (its anchor) does.
    """
    if para_text(p).strip():
        return True
    for tag in (W + "drawing", W + "pict", W + "object", M + "oMath", M + "oMathPara",
                W + "footnoteReference", W + "endnoteReference", W + "commentReference", W + "sym"):
        if any(not in_textbox(node) for node in p.iter(tag)):
            return True
    return False


_ANCHOR_TAGS = tuple(W + t for t in ("bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "fldChar",
                                     "instrText", "fldSimple", "permStart", "permEnd"))


def has_anchor(p: etree._Element) -> bool:
    """A bookmark, comment range or field boundary: a blank paragraph that holds one must not be thrown away."""
    return any(node.tag in _ANCHOR_TAGS for node in p.iter())


def is_discardable_sdt(sdt: etree._Element) -> bool:
    gallery = sdt.find(f"{W}sdtPr/{W}docPartObj/{W}docPartGallery")
    return gallery is not None and gallery.get(W + "val", "").lower() in DISCARDABLE_GALLERIES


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
Expected: `23 passed`。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/analyze/docx_patterns.py \
  src/thesis_format/analyze/docx_reader.py \
  tests/word_draft/test_reader_and_patterns.py
git commit -m "feat(analyze): add docx reading helpers and the text patterns of hand-typed drafts" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 3: 开始前的检查：打开文件、修订、不能放回去的结构、批注、文本框

`open_docx(source)` 打开 .docx：不是 ZIP、缺 `[Content_Types].xml`、XML 损坏都转成中文的 `InvalidDocxError`（`BuildError` 的子类，所以 CLI 把它当报错打印，退出码 1，没有 traceback）。

`preflight(doc)` 在 analyze 和 build 开头各调一次，按这个顺序：

1. **修订**：扫包里**所有** `.xml` 部件（页眉页脚、customXml 都算），22 种修订元素；有就抛 `RevisionError`，消息列出每一类的数量，并说明先去 WPS 或 Word 里接受或拒绝。某个 `.xml` 部件解析失败也是错误，不能跳过（跳过会漏掉里面的修订）。
2. **不能放回去的结构**（`check_body`）：正文最外层除了段落、表格、内容控件，只允许书签、批注范围、`proofErr`、`permStart/End` 这类**标记**和节属性；别的（`w:altChunk`、`w:customXml`…）抛 `UnsupportedDocxError`，写明是正文第几个子节点。内容控件只有 Word 自带的「目录」「封面」库可以（build 丢弃它），其他的也抛 `UnsupportedDocxError`，写明是第几个块。**普通内容控件在这一步拒绝**，analyze 和 build 都一样。
3. 批注只返回一条提示，继续。

`find_textboxes` 找出锚着文本框或形状的段落，跳过 `mc:Fallback` 里的副本。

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
    REVISION_LABELS, InvalidDocxError, RevisionError, UnsupportedDocxError, count_comments, count_revisions, find_textboxes,
    preflight,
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
    "tblPrExChange": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tblPrEx><w:tblPrExChange {_A}><w:tblPrEx/></w:tblPrExChange></w:tblPrEx></w:tr></w:tbl>',
    "cellDel": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr><w:cellDel {_A}/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
    "cellMerge": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr><w:cellMerge {_A}/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
    "customXmlInsRangeStart": f'<w:p><w:customXmlInsRangeStart {_A}/></w:p>',
    "customXmlDelRangeStart": f'<w:p><w:customXmlDelRangeStart {_A}/></w:p>',
    "customXmlMoveFromRangeStart": f'<w:p><w:customXmlMoveFromRangeStart {_A}/></w:p>',
    "customXmlMoveToRangeStart": f'<w:p><w:customXmlMoveToRangeStart {_A}/></w:p>',
    "numberingChange": f'<w:p><w:pPr><w:numberingChange {_A} w:original="1"/></w:pPr></w:p>',
    "cellIns": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr><w:cellIns {_A}/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
    "paragraph mark": f'<w:p><w:pPr><w:rPr><w:ins {_A}/></w:rPr></w:pPr></w:p>',
}


def doc_with(xml: str):
    doc = Document()
    append_xml(doc, xml)
    return doc


def test_every_revision_label_has_a_sample_that_is_really_run():
    assert set(REVISION_LABELS) <= set(REVISIONS)  # 22 element names, none left without an example below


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


def test_a_tracked_change_in_a_header_or_footer_stops_the_run_too(make_draft, tmp_path):
    for part in ("word/header1.xml", "word/footer2.xml"):
        path = edit_part(make_draft(), tmp_path / "h.docx", part,
                         lambda xml: xml.replace("<w:p>", f'<w:p><w:ins {_A}><w:r><w:t>x</w:t></w:r></w:ins>', 1))
        with pytest.raises(RevisionError, match="插入 1 处"):
            preflight(Document(str(path)))


def test_a_part_that_is_not_xml_is_an_error_not_a_skipped_part(make_draft, tmp_path):
    path = edit_part(make_draft(), tmp_path / "bad.docx", "word/footnotes.xml", lambda xml: xml[: len(xml) // 2])
    with pytest.raises(InvalidDocxError, match="word/footnotes.xml 不是合法的 XML"):
        preflight(Document(str(path)))


def test_revisions_in_a_custom_xml_part_are_found(make_draft, tmp_path):
    path = edit_part(make_draft(), tmp_path / "c.docx", "customXml/item1.xml",
                     lambda xml: '<root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                                 f'<w:ins {_A}/></root>')
    with pytest.raises(RevisionError, match="插入 1 处"):
        preflight(Document(str(path)))


@pytest.mark.parametrize("child, name", [('<w:altChunk r:id="rId9"/>', "altChunk"), ("<w:customXml w:element='x'><w:p/></w:customXml>", "customXml")])
def test_a_body_child_that_is_no_block_and_no_marker_is_refused_with_its_position(child, name):
    with pytest.raises(UnsupportedDocxError) as exc:
        preflight(doc_with("<w:p/><w:p/>" + child))
    assert f"正文的第 3 个子节点是 {name}" in str(exc.value)


def test_markers_between_blocks_are_fine():
    markers = ('<w:bookmarkStart w:id="1" w:name="a"/><w:bookmarkEnd w:id="1"/><w:commentRangeStart w:id="2"/><w:commentRangeEnd w:id="2"/>'
               '<w:proofErr w:type="spellStart"/><w:permStart w:id="3" w:edGrp="everyone"/><w:permEnd w:id="3"/>')
    assert preflight(doc_with("<w:p/>" + markers + "<w:p/>")) == []


def test_an_ordinary_content_control_is_refused_in_preflight_and_a_generated_page_is_not():
    from docx_samples import _SDT

    with pytest.raises(UnsupportedDocxError, match="第 2 个块是内容控件"):
        preflight(doc_with("<w:p/>" + _SDT))
    toc = _SDT.replace("<w:alias", '<w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj><w:alias')
    assert preflight(doc_with("<w:p/>" + toc)) == []


def test_open_docx_turns_a_broken_package_into_a_chinese_error(tmp_path):
    import zipfile

    from thesis_format.analyze.docx_preflight import open_docx

    bad = tmp_path / "bad.docx"
    bad.write_bytes(b"not a zip")
    no_types = tmp_path / "no_types.docx"
    with zipfile.ZipFile(no_types, "w") as z:
        z.writestr("word/document.xml", "<w:document/>")
    broken_xml = tmp_path / "broken.docx"
    Document().save(str(broken_xml))
    broken_xml = edit_part(broken_xml, tmp_path / "broken2.docx", "word/document.xml", lambda xml: xml[:200])
    for path in (bad, no_types, broken_xml):
        with pytest.raises(InvalidDocxError, match="不是有效的 .docx 文件"):
            open_docx(str(path))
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

import zipfile
from collections import Counter

from docx import Document
from docx.document import Document as DocumentType
from docx.opc.exceptions import PackageNotFoundError
from lxml import etree

from thesis_format.analyze.docx_reader import BLOCK_TAGS, BODY_MARKER_TAGS, MC, W, body_blocks, is_discardable_sdt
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


class InvalidDocxError(BuildError):
    """The file is not a readable .docx."""


def open_docx(source) -> Document:
    """Open a .docx (path or file object); a broken package becomes a Chinese error, not a traceback."""
    try:
        return Document(source)
    except (PackageNotFoundError, zipfile.BadZipFile, KeyError, etree.XMLSyntaxError, ValueError) as exc:
        raise InvalidDocxError(f"不是有效的 .docx 文件，或者文件已经损坏（{type(exc).__name__}：{exc}）。"
                               ".doc 请先在 Word 或 WPS 里另存为 .docx") from exc


def _xml_parts(doc: DocumentType) -> list[tuple[str, etree._Element]]:
    """Every XML part of the package, headers and footers included: tracked changes there count as well."""
    parts = []
    for part in doc.part.package.iter_parts():
        name = str(part.partname)
        if not name.endswith(".xml"):
            continue
        try:
            parts.append((name, etree.fromstring(part.blob)))
        except etree.XMLSyntaxError as exc:
            raise InvalidDocxError(f"{name} 不是合法的 XML（{exc}），文件可能已经损坏，没法检查里面有没有修订") from exc
    return parts


def count_revisions(doc: DocumentType) -> Counter:
    """Tracked changes by label, over the whole package."""
    counts: Counter = Counter()
    for _, root in _xml_parts(doc):
        for node in root.iter():
            label = _REVISION_TAGS.get(node.tag)
            if label:
                counts[label] += 1
    return counts


def count_comments(doc: DocumentType) -> int:
    for name, root in _xml_parts(doc):
        if name == "/word/comments.xml":
            return len(root.findall(W + "comment"))
    return 0


def find_textboxes(doc: DocumentType) -> list[int]:
    """1-based block indexes of paragraphs that anchor a text box or a shape with text."""
    found = []
    for n, block in enumerate(body_blocks(doc), start=1):
        for box in block.iter(W + "txbxContent"):
            if not any(a.tag == MC + "Fallback" for a in box.iterancestors()):
                found.append(n)
                break
    return found


def check_body(doc: DocumentType) -> None:
    """Refuse what the build cannot place safely: a body child that is no block and no marker (``w:altChunk``,
    ``w:customXml``…), and a content control that is not a generated page.

    Bookmark and comment-range markers and the section properties are fine: the build carries them along.
    """
    allowed = BLOCK_TAGS + BODY_MARKER_TAGS + (W + "sectPr",)
    for n, child in enumerate(doc.element.body, start=1):
        if child.tag not in allowed:
            raise UnsupportedDocxError(
                f"正文的第 {n} 个子节点是 {etree.QName(child).localname}，程序没法安全地处理它，继续的话它里面的内容会丢。"
                "请在 Word 或 WPS 里把它的内容变成普通段落或表格，保存后重新运行。")
    for n, block in enumerate(body_blocks(doc), start=1):
        if block.tag == W + "sdt" and not is_discardable_sdt(block):
            raise UnsupportedDocxError(
                f"第 {n} 个块是内容控件（w:sdt），程序没法安全地处理它。"
                "请在 Word 或 WPS 里右键它，选「删除内容控件」（保留内容），保存后重新运行。")


def preflight(doc: DocumentType) -> list[str]:
    """Raise when the draft cannot be processed; otherwise return notices for the user.

    Order: tracked changes (anywhere in the package, headers and footers too), then structures the
    build cannot place (:func:`check_body`). Comments are only announced.
    """
    revisions = count_revisions(doc)
    if revisions:
        detail = "，".join(f"{label} {count} 处" for label, count in revisions.items())
        raise RevisionError(
            f"初稿里有修订（{detail}）。程序不替你决定保留哪个版本的文字，"
            "请先在 WPS 或 Word 里接受或拒绝全部修订，保存后再重新运行。"
        )
    check_body(doc)
    notices = []
    comments = count_comments(doc)
    if comments:
        notices.append(f"初稿里有 {comments} 条批注，批注会保留在副本里。")
    return notices
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_preflight.py -q`
Expected: `36 passed, 1 skipped`（跳过的是需要 `OOXML_XSD_DIR` 的 schema 覆盖测试）。

Run: `OOXML_XSD_DIR=$(cat <临时目录>/p1_xsd_dir) uv run pytest tests/word_draft/test_preflight.py -q`
Expected: `37 passed`：从 `wml.xsd` 里推出的修订元素集合，都在 `REVISION_LABELS` 里。`<临时目录>/p1_xsd_dir` 是 P1 记录的 XSD 目录，换了机器就改成实际路径。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/analyze/docx_preflight.py \
  tests/word_draft/test_preflight.py
git commit -m "feat(analyze): stop on tracked changes, announce comments, list text boxes" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 4: analyze：给每个块标角色和置信度

规则表在上面的「识别规则」里，这个任务把它写成 `_Classifier`：先找封面的终点，再从那里往后逐块判断，用两个「模式」（`toc`、`decl`）记住自己正在丢弃旧目录或旧声明页，用 `section` 记住自己在摘要、参考文献、附录还是符号说明里。`analyze_docx` 把结果写成 `structure.json`，返回 `DocxAnalysis(structure, notices)`，`notices` 是要打印给用户的提示：批注、文本框、没有结束的目录域、没识别到的摘要和关键词、标题里的引用、三级标题缺父级。

注意 `analyze_docx` 先调 `preflight`，有修订、不能放回去的结构就在写任何文件之前停下来。

几个容易写错的地方，每个都有反例测试：标题的字以数字开头（「1.3 3D模型」）是标题，「1.5 倍提升」不是，区别在编号接不接得上；符号表标题和表之间可以有说明段；封面只在第一个可信的正文标题**之前**找（否则「第1章 …、目录、第2章」会把整章当封面）；旧目录、旧声明页的判断在块类型分派**之前**做（声明页上的签名表要跟着丢掉）；没有标题样式时，编号和图题的模式只是弱证据（「1.5 倍提升」「3.5 倍的提升」「图1-1 给出了结果」都要降到 0.8 以下交给人确认）；样式和编号冲突以样式为准；固定标题名（参考文献、结论…）覆盖样式，是设计上的例外，文件头注释和测试里都写明了。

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
    assert [b.text for b in blocks if b.role == "equation"] == ["[公式] (1-1)", "[公式] （1-2）", "[公式] (1-3)"]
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


def test_when_the_style_and_the_number_disagree_the_style_wins_with_a_low_confidence(tmp_path):
    s = tiny(tmp_path, plain("1.1 背景", style="Heading1"), plain("1.1 背景"))
    assert [(b.role, b.confidence) for b in s.blocks] == [("heading_1", 0.7), ("heading_2", 0.9)]


def test_sentences_that_look_like_numbering_or_captions_stay_body_text(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("3.5 倍的提升，效果显著。"),
             plain("图1-1 表明方法有效。以下说明原因，共有一百多字。" * 4), plain("图1-1所示为系统框图。"))
    assert [b.role for b in s.blocks] == ["heading_1", "body", "body", "body"]


def test_a_caption_pattern_is_only_trusted_next_to_its_picture_or_table(tmp_path):
    picture = '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="100" cy="100"/></wp:inline></w:drawing></w:r></w:p>'
    table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>甲</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), picture, plain("图1-1 整体流程"), plain("表1-1 统计"), table,
             plain("图1-2 给出了结果"), plain("表1-2 说明了数据"))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [
        ("figure", 0.9), ("figure_caption", 0.9), ("table_caption", 0.9), ("table", 0.95),
        ("figure_caption", 0.7), ("table_caption", 0.7)]  # the last two have no figure or table beside them


def test_a_caption_without_a_space_after_the_number_needs_review(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("图1-1整体流程"))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [("figure_caption", 0.7)]


def test_a_number_that_does_not_continue_the_numbering_is_a_weak_heading(tmp_path):
    """Without a heading style "1.5 倍提升" and "3.5 倍的提升" are sentences, not sections 1.5 and 3.5."""
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("1.1 研究背景"), plain("1.5 倍提升"), plain("3.5 倍的提升"),
             plain("1.2 研究内容"), plain("1.2.1 研究现状"), plain("1.2.3 跳号的小节"))
    assert [(b.text, b.role, b.confidence) for b in s.blocks[1:]] == [
        ("1.1 研究背景", "heading_2", 0.9), ("1.5 倍提升", "heading_2", 0.6), ("3.5 倍的提升", "heading_2", 0.6),
        ("1.2 研究内容", "heading_2", 0.9), ("1.2.1 研究现状", "heading_3", 0.9), ("1.2.3 跳号的小节", "heading_3", 0.6)]
    assert [b.index for b in s.needs_review()] == [3, 4, 7]


def test_a_cover_search_stops_at_the_first_chapter_so_a_chapter_is_never_swallowed(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("本文的结果。"), plain("目录"), plain("第2章 方法", style="Heading1"),
             plain("方法的内容。"))
    assert [(b.role, b.confidence) for b in s.blocks] == [("heading_1", 0.97), ("body", 0.9), ("discard", 0.95), ("heading_1", 0.97), ("body", 0.9)]


def test_a_signature_table_on_the_old_declaration_page_is_discarded_with_the_page(tmp_path):
    table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>作者签名</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("正文。"), plain("独创性声明"), plain("本人声明。"), table,
             plain("学位论文授权使用声明"), table, plain("致谢"), plain("感谢。"))
    assert [(b.kind, b.role) for b in s.blocks] == [
        ("paragraph", "heading_1"), ("paragraph", "body"), ("paragraph", "discard"), ("paragraph", "discard"), ("table", "discard"),
        ("paragraph", "discard"), ("table", "discard"), ("paragraph", "acknowledgement"), ("paragraph", "body")]


def test_an_appendix_title_longer_than_twelve_characters_is_still_an_appendix(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("附录A 网络结构参数及其详细取值的说明"), plain("附录中给出了更多的数据。"))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [("appendix_heading", 0.95), ("body", 0.9)]


def test_a_fixed_title_beats_the_style_but_a_style_beats_a_number(tmp_path):
    """The design lets a fixed title name override the style (a Heading 1 "参考文献" is the references heading)."""
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("结论", style="Heading1"), plain("参考文献", style="Heading1"),
             plain("致谢", style="Heading1"), plain("其他标题", style="Heading1"))
    assert [b.role for b in s.blocks[1:]] == ["conclusion", "references_heading", "acknowledgement", "heading_1"]


def test_a_paragraph_that_only_holds_an_anchor_is_not_thrown_away(tmp_path):
    marker = '<w:p><w:bookmarkStart w:id="1" w:name="a"/><w:bookmarkEnd w:id="1"/></w:p>'
    field_end = '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), marker, field_end, "<w:p/>")
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [("body", 0.7), ("body", 0.7), ("discard", 0.95)]


def test_a_heading_without_its_parent_is_noticed():
    from thesis_format.analyze.docx_analyzer import headings_without_parent

    roles = [(1, "heading_1"), (2, "heading_3"), (3, "heading_2"), (4, "heading_3"), (5, "conclusion"), (6, "heading_3")]
    assert headings_without_parent(roles) == [2, 6]


def test_the_notices_name_a_third_level_heading_without_a_second_level_one(tmp_path):
    doc = Document()
    append_xml(doc, plain("第1章 绪论", style="Heading1") + plain("1.1.1 小节", style="Heading3"))
    doc.save(str(tmp_path / "t.docx"))
    notices = analyze_docx(tmp_path / "t.docx", tmp_path / "s.json").notices
    assert any("第 2 个块是三级标题" in n and "缺少父级标题" in n for n in notices)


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


def test_a_heading_whose_words_begin_with_a_digit_is_a_heading_but_a_sentence_like_it_is_not_trusted(tmp_path):
    """"1.3 3D模型" continues the numbering; "1.5 倍提升" does not, although both have a digit-led title or number."""
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("1.1 研究背景"), plain("1.2 研究内容"), plain("1.3 3D模型"),
             plain("1.5 倍提升"), plain("1.4 4G 网络"), plain("2.5 倍的速度"))
    assert [(b.text, b.role, b.confidence) for b in s.blocks[1:]] == [
        ("1.1 研究背景", "heading_2", 0.9), ("1.2 研究内容", "heading_2", 0.9), ("1.3 3D模型", "heading_2", 0.9),
        ("1.5 倍提升", "heading_2", 0.6), ("1.4 4G 网络", "heading_2", 0.9), ("2.5 倍的速度", "heading_2", 0.6)]


def test_the_symbol_table_may_come_after_a_note_and_a_second_table_is_an_ordinary_table(tmp_path):
    table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>符号</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    s = tiny(tmp_path, plain("摘要"), plain("摘要内容。"), plain("关键词：甲；乙"), plain("主要符号说明"), plain("下表按字母排列。"), table, table,
             plain("第1章 绪论", style="Heading1"), table)
    assert [(b.kind, b.role) for b in s.blocks[3:]] == [
        ("paragraph", "heading_1"), ("paragraph", "body"), ("table", "symbol_table"), ("table", "table"),
        ("paragraph", "heading_1"), ("table", "table")]
    assert s.options.lists == ["symbols"]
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
only ever gives a low confidence.

Two deliberate exceptions to "the style wins": a fixed title name overrides the style when the whole
line *is* that name (a "参考文献" in Heading 1 is a ``references_heading``, not a ``heading_1``), and
a numbering pattern that disagrees with the style gives way to the style, with a low confidence.

A numbering pattern alone is weak evidence ("1.5 倍提升" is a sentence), so a pattern without a heading
style is only trusted when it continues the numbers seen so far; a caption pattern ("图1-1 …") is only
trusted next to the picture or table it names.

The cover is everything before the first "摘要", "ABSTRACT" or "目录" title, but the search stops at the first
credible chapter heading, so a chapter is never swallowed. The old table of contents and the old
declaration page are discarded too; a region is decided before the type of a block is looked at.
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from lxml import etree

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_preflight import UnsupportedDocxError, find_textboxes, open_docx, preflight
from thesis_format.analyze.docx_reader import (
    MC, W, StyleIndex, body_blocks, formula_children, has_anchor, has_visible_content, heading_level,
    in_textbox, is_discardable_sdt, is_formula_object, norm, para_text, paragraph_style_id, runs_of,
)
from thesis_format.errors import refuse_overwrite
from thesis_format.layout.citations import CITATION_RE
from thesis_format.structure import Block, Options, Structure, save_structure, sha256_of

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
        self.symbols_table_seen = False  # the first table after the symbol list title is the symbol table
        self.numbers = [0, 0, 0]  # chapter, section, subsection counted so far (hand-typed numbers win)

    # -- titles that stand alone
    def _title_key(self, p: etree._Element) -> str:
        raw = para_text(p).strip()
        if pat.APPENDIX_RE.match(raw) and len(raw) <= 80 and not raw.endswith(tuple(pat.SENTENCE_END)):
            return "appendix"  # "附录A 某某较长的标题" is longer than any other fixed title
        text = norm(raw)
        if not text or len(text) > 12:
            return ""
        if text in pat.ABSTRACT_TITLES:
            return "abstract"
        if text.lower() in pat.ABSTRACT_EN_TITLES:
            return "abstract_en"
        if text in pat.LIST_TITLES:
            return "list"
        if text in pat.DECLARATION_TITLES:
            return "declaration"
        if text in pat.SYMBOL_TITLES:
            return "symbols"
        chapter = pat.CHAPTER_RE.match(raw)
        core = norm(chapter.group(2)) if chapter else text
        if core in pat.CONCLUSION_TITLES:
            return "conclusion"
        if text in pat.REFERENCE_TITLES:
            return "references"
        if text in pat.ACKNOWLEDGEMENT_TITLES:
            return "acknowledgement"
        return ""

    def _is_hard_title(self, p: etree._Element) -> bool:
        key = self._title_key(p)
        if key in ("abstract", "abstract_en", "conclusion", "references", "acknowledgement", "appendix", "symbols"):
            return True
        return bool(pat.CHAPTER_RE.match(para_text(p).strip())) or heading_level(p, self.styles) == 1

    # -- anchor of the cover
    def _credible_chapter(self, pos: int) -> bool:
        block = self.blocks[pos]
        if block.tag != W + "p" or pos in self.toc_members:
            return False
        text = para_text(block).strip()
        return bool(pat.CHAPTER_RE.match(text)) and len(text) <= 80 and not pat.TOC_LINE_RE.match(text)

    def cover_end(self) -> tuple[int, float]:
        """Position of the first "摘要" / "ABSTRACT" / "目录" title; everything before it is the cover.

        The search stops at the first credible chapter heading ("第N章 …"): a "目录" that stands after the
        first chapter is a table of contents inside the text, and the chapter is not a cover. Without
        a title, the first chapter heading ends the cover, with a low confidence.
        """
        chapter = next((pos for pos in range(len(self.blocks)) if self._credible_chapter(pos)), None)
        for pos, block in enumerate(self.blocks):
            if chapter is not None and pos >= chapter:
                break
            if block.tag == W + "p" and pos not in self.toc_members \
                    and self._title_key(block) in ("abstract", "abstract_en", "list"):
                return pos, 0.9
        if chapter is not None:
            return chapter, 0.6
        return 0, 1.0

    # -- main entry
    def classify(self) -> list[Classified]:
        start, cover_confidence = self.cover_end()
        out: list[Classified] = [Classified("discard", cover_confidence)] * start
        for pos in range(start, len(self.blocks)):
            result = self._one(pos)
            out.append(result)
            self.previous_role = result.role
        return self._check_captions(out)

    @staticmethod
    def _check_captions(out: list[Classified]) -> list[Classified]:
        """A caption pattern is only trusted next to the picture or table it names: "图1-1 给出了结果" is a sentence."""
        wanted = {"figure_caption": "figure", "table_caption": "table"}
        for i, result in enumerate(out):
            if result.role not in wanted or result.confidence != 0.9:
                continue
            around = [out[j].role for j in (i - 1, i + 1) if 0 <= j < len(out)]
            if wanted[result.role] not in around:
                out[i] = Classified(result.role, 0.7)
        return out

    def _one(self, pos: int) -> Classified:
        block = self.blocks[pos]
        if block.tag == W + "sdt":
            return self._sdt(pos, block)
        if pos in self.toc_members:
            return Classified("discard", 0.9)
        key = self._title_key(block) if block.tag == W + "p" else ""
        if key == "list":
            self.mode, self.section = "toc", None
            return Classified("discard", 0.95)
        if key == "declaration":
            self.mode, self.section = "decl", None
            return Classified("discard", 0.9)
        # the old contents list and the old declaration page are decided before the type of the block is
        # looked at: a signature table on the declaration page is not a table of the thesis
        if self.mode == "toc":
            if block.tag == W + "p" and _is_toc_entry(block, self.styles):
                return Classified("discard", 0.9)
            self.mode = None
        if self.mode == "decl":
            if block.tag == W + "p" and self._is_hard_title(block):
                self.mode = None
            else:
                return Classified("discard", 0.9)
        if block.tag == W + "tbl":
            return self._table(block)
        return self._paragraph(block, key)

    def _sdt(self, pos: int, sdt: etree._Element) -> Classified:
        if is_discardable_sdt(sdt):
            return Classified("discard", 0.9)
        raise UnsupportedDocxError(
            f"第 {pos + 1} 个块是内容控件（w:sdt），程序没法安全地处理它。"
            "请在 Word 或 WPS 里右键它，选「删除内容控件」（保留内容），保存后重新运行。"
        )

    def _table(self, tbl: etree._Element) -> Classified:
        if self.section == "symbols" and not self.symbols_table_seen:
            self.symbols_table_seen = True  # a note may stand between the title and the table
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
            # a blank paragraph that holds a bookmark, a comment range or a field boundary is kept for a person to look at
            return Classified("body", 0.7) if has_anchor(p) else Classified("discard", 0.95)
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
            if key == "symbols":
                self.symbols_table_seen = False
            if key == "conclusion":
                self._count(1, pat.chapter_number(text))
            self.expect_appendix_title = key == "appendix" and not pat.APPENDIX_RE.match(text).group(2).strip()
            return Classified(simple[key], 0.95)
        return None

    def _appendix_title(self, key: str, text: str) -> Optional[Classified]:
        """The line under a stand-alone "附录A": short, no sentence punctuation, not a numbered heading."""
        numbered = pat.CHAPTER_RE.match(text) or pat.SECTION_RE.match(text)
        if key or numbered or len(text) > _SHORT or text.endswith(tuple(pat.SENTENCE_END)):
            return None
        return Classified("appendix_title", 0.85)

    def _count(self, level: int, typed: Optional[int] = None) -> None:
        """Remember a heading of ``level`` (typed: the number the author wrote, when we could read it)."""
        self.numbers[level - 1] = typed if typed is not None else self.numbers[level - 1] + 1
        for deeper in range(level, 3):
            self.numbers[deeper] = 0

    def _continues_numbering(self, level: int, text: str) -> bool:
        """Does a hand-typed "1.2" / "1.2.1" continue the numbers counted so far?

        "1.5 倍提升" after section 1.1 does not; "1.2" after "1.1" does.
        """
        match = (pat.SECTION_RE if level == 2 else pat.SUBSECTION_RE).match(text)
        typed = [int(g) for g in match.groups()[:level]]
        expected = self.numbers[: level - 1] + [self.numbers[level - 1] + 1]
        return typed == expected

    def _heading(self, p: etree._Element, text: str, style_level: Optional[int]) -> Optional[Classified]:
        numbered = None
        if len(text) <= 80 and not text.endswith(tuple(pat.SENTENCE_END)):
            sub, sec = pat.SUBSECTION_RE.match(text), pat.SECTION_RE.match(text)
            if pat.CHAPTER_RE.match(text):
                numbered = 1
            elif sub and sub.group(4):
                numbered = 3
            elif sec and sec.group(3):  # "1.3 3D模型" is a heading; whether "1.5 倍提升" is one is decided by the numbering
                numbered = 2
        if style_level:  # the style wins over a numbering pattern that says something else (spec 6.1)
            level = min(style_level, 3)
            self.section = None
            typed = pat.chapter_number(text) if level == 1 else None
            self._count(level, typed)
            if numbered and numbered != style_level:
                return Classified(f"heading_{level}", 0.7)
            return Classified(f"heading_{level}", 0.97 if numbered else (0.95 if style_level <= 3 and len(text) <= 80 else 0.6))
        if numbered:
            self.section = None
            if numbered == 1:
                self._count(1, pat.chapter_number(text))
                return Classified("heading_1", 0.9)
            # without a heading style a number is weak evidence: trust it only when it continues the numbering
            fits = self._continues_numbering(numbered, text)
            if fits:  # a doubtful line must not move the counters for the lines after it
                self._count(numbered, int(re.findall(r"\d+", text)[numbered - 1]))
            return Classified(f"heading_{numbered}", 0.9 if fits else 0.6)
        return None

    def _caption(self, p: etree._Element, text: str) -> Optional[Classified]:
        match = pat.CAPTION_RE.match(text)
        named = _style_name(p, self.styles) in ("caption", "题注", "图题", "表题")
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


def headings_without_parent(roles: list[tuple[int, str]]) -> list[int]:
    """Indexes of the ``heading_3`` blocks that have no ``heading_2`` before them in their chapter.

    ``roles`` is ``(index, role)`` in document order. Numbering such a heading would give "1.0.1".
    """
    found, has_section = [], False
    for index, role in roles:
        if role in ("heading_1", "conclusion"):
            has_section = False
        elif role == "heading_2":
            has_section = True
        elif role == "heading_3" and not has_section:
            found.append(index)
    return found


def _collect_notices(doc, notices: list[str], blocks: list[etree._Element], structure_blocks: list[Block],
                     classifier: _Classifier) -> list[str]:
    if classifier.open_toc:
        notices.append("目录域没有结束（缺少 end 标记），按目录样式和页码格式识别旧目录，请核对被丢弃的部分。")
    for index in find_textboxes(doc):
        notices.append(f"第 {index} 个块里有文本框或形状，里面的文字不会套用格式，请在 WPS 里手动检查。")
    roles = {b.role for b in structure_blocks}
    for role, label in (("abstract", "摘要"), ("keywords", "关键词"), ("abstract_en", "ABSTRACT"),
                        ("keywords_en", "KEYWORDS"), ("heading_1", "正文章节"), ("conclusion", "结论"),
                        ("references_heading", "参考文献"), ("acknowledgement", "致谢")):
        if role not in roles:
            notices.append(f"没有识别到{label}。")
    for index in headings_without_parent([(b.index, b.role) for b in structure_blocks]):
        notices.append(f"第 {index} 个块是三级标题，但它前面没有二级标题（缺少父级标题），build 会报错，请先改角色或补上二级标题。")
    for b in structure_blocks:
        text = para_text(blocks[b.index - 1]).strip() if b.kind == "paragraph" else ""
        if b.role in ("heading_1", "heading_2", "heading_3", "conclusion", "references_heading", "acknowledgement",
                      "appendix_heading", "appendix_title") \
                and CITATION_RE.search(text):
            notices.append(f"第 {b.index} 个块是标题，里面有引用标注，build 会报错，请先改掉：{text}")
    return notices


def analyze_docx(source: Path, output: Path) -> DocxAnalysis:
    refuse_overwrite(output, source)
    doc = open_docx(str(source))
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
Expected: `39 passed`。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/analyze/docx_analyzer.py \
  tests/word_draft/test_analyzer.py
git commit -m "feat(analyze): identify the role of every block of a Word draft" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 5: 就地改文字，引用标注设上标

build 要在不破坏段落里其他东西（图片、公式、书签、批注锚点、域）的前提下改文字，所以所有改文字的操作都按「段落可见文字的字符位置」定位，只动 `w:t`、`w:tab`、`w:br` 里的内容：

- `delete_range(p, start, end)`：删掉第 start 到 end 个字符；`insert_text_at_start`；`replace_text(p, 新文字)`：**在原来的文字范围里改**（第一段文字换成新词，其余清空，节点不动），所以书签、批注范围、超链接、域结果留在原处，不会出现「标题写到了书签开始标记前面」。
- `segments(p)`：段落里的 `w:t` 节点，按「中间没有换行、制表符、域边界、图片、对象、脚注或批注引用」分成一段一段；书签不算边界，文本框、公式、`mc:Fallback` 里的不算。`style_range(p, 段号, lo, hi, apply)` 在段内按字符位置，**在文本节点上**拆 run：被拆的 run 里，切点之后的文字和它后面的所有子节点（制表符、图片、脚注标记…）一起搬进复制出来的新 run（`rPr` 复制一份），所以这些子节点的顺序和个数不变。引用标注、关键词标签加粗都靠它。`set_bold` 遇到 `b=0`、`b=false`、`b=off` 会改成真的加粗。

`superscript_citations(p)`：对每一段先把文字拼起来，用 P2 的 `split_citations`（正则和「`[0]` 不是引用」「`[3-1]` 倒序不是引用」等规则都在那里）找标注，再拆 run、设 `vertAlign=superscript`；**整个标注已经是上标的不拆**（不动，不计数）。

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
from thesis_format.build.docx_text import (
    delete_range, insert_text_at_start, replace_text, segment_text, segments, set_bold, style_range,
)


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


def shape(p) -> list[str]:
    """The non-text children of every run, in order: to see that nothing was lost, copied or moved."""
    return [c.tag.split("}")[1] for run in p.iter(W + "r") for c in run if c.tag not in (W + "rPr", W + "t")]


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


def test_replace_text_changes_the_words_inside_their_range_so_anchors_keep_their_places():
    p = paragraph('<w:bookmarkStart w:id="1" w:name="b"/>', '<w:commentRangeStart w:id="0"/>', r("致  谢"),
                  '<w:commentRangeEnd w:id="0"/>', '<w:bookmarkEnd w:id="1"/>')
    replace_text(p, "致谢")
    assert para_text(p) == "致谢"
    assert [c.tag.split("}")[1] for c in p] == ["pPr", "bookmarkStart", "commentRangeStart", "r", "commentRangeEnd", "bookmarkEnd"]


def test_replace_text_keeps_a_hyperlink_and_empties_the_other_pieces():
    p = paragraph('<w:hyperlink r:id="rId9"><w:r><w:t>参考</w:t></w:r></w:hyperlink>', r("文献"), '<w:r><w:tab/></w:r>')
    replace_text(p, "参考文献")
    assert para_text(p) == "参考文献" and p.find(W + "hyperlink") is not None and len(list(p.iter(W + "r"))) == 1


def test_replace_text_in_a_paragraph_without_text_writes_a_run():
    p = paragraph('<w:bookmarkStart w:id="1" w:name="b"/>')
    replace_text(p, "致谢")
    assert para_text(p) == "致谢" and p.find(W + "bookmarkStart") is not None


# ----- segments and bold -------------------------------------------------------------------------

def test_a_bookmark_does_not_end_a_segment_but_a_tab_a_break_a_field_and_a_picture_do():
    p = paragraph(r("[1"), '<w:bookmarkStart w:id="1" w:name="b"/>', r("]"), '<w:r><w:tab/></w:r>', r("甲"),
                  '<w:r><w:br/></w:r>', r("乙"), '<w:r><w:fldChar w:fldCharType="begin"/></w:r>', r("丙"),
                  '<w:r><w:drawing/></w:r>', r("丁"))
    assert [segment_text(s) for s in segments(p)] == ["[1]", "甲", "乙", "丙", "丁"]


def test_style_range_splits_runs_at_the_edges():
    p = paragraph(r("关键词：深度学习"))
    assert style_range(p, 0, 0, 4, set_bold) == 1
    assert [(t, bool(run.find(f"{W}rPr/{W}b") is not None)) for run in p.iter(W + "r")
            for t in ["".join(x.text for x in run.iter(W + "t"))]] == [("关键词：", True), ("深度学习", False)]


def test_set_bold_switches_an_explicit_not_bold_on():
    for off in ('<w:b w:val="0"/>', '<w:b w:val="false"/>', '<w:b w:val="off"/><w:bCs w:val="0"/>'):
        p = paragraph(r("关键词：", off))
        assert style_range(p, 0, 0, 4, set_bold) == 1
        run = p.find(f".//{W}r")
        assert run.find(f"{W}rPr/{W}b").get(W + "val") is None  # a plain <w:b/> is on
        assert [c.tag.split("}")[1] for c in run.find(W + "rPr")] == ["b", "bCs"]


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


def test_a_mark_that_is_already_superscript_is_left_alone_and_not_split():
    p = paragraph(r("见[1]处", "<w:vertAlign w:val='superscript'/>"))
    assert superscript_citations(p) == 0
    assert marks(p) == [("见[1]处", "sup")]  # one run, not three
    q = paragraph(r("[1]", "<w:vertAlign w:val='superscript'/>"))
    assert superscript_citations(q) == 0 and marks(q) == [("[1]", "sup")]


def test_a_tab_a_break_or_a_field_between_the_parts_means_it_is_not_one_mark():
    for barrier in ('<w:r><w:tab/></w:r>', '<w:r><w:br/></w:r>', '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'):
        p = paragraph(r("[1"), barrier, r("]"))
        assert superscript_citations(p) == 0, barrier


def test_a_mark_split_over_two_text_nodes_with_a_bookmark_between_is_found():
    p = paragraph(r("见[1"), '<w:bookmarkStart w:id="1" w:name="b"/>', '<w:bookmarkEnd w:id="1"/>', r("]处"))
    assert superscript_citations(p) == 2
    assert marks(p) == [("见", ""), ("[1", "sup"), ("]", "sup"), ("处", "")]
    assert [c.tag.split("}")[1] for c in p] == ["pPr", "r", "r", "bookmarkStart", "bookmarkEnd", "r", "r"]


@pytest.mark.parametrize("other", ["<w:tab/>", "<w:br/>", "<w:fldChar w:fldCharType='end'/>", "<w:drawing/>",
                                   "<w:footnoteReference w:id='1'/>", "<w:commentReference w:id='0'/>"])
def test_other_children_of_the_same_run_keep_their_order_and_number(other):
    """One run holds text, a non-text child and more text; the mark sits in the first text node."""
    p = paragraph(f"<w:r><w:rPr><w:b/></w:rPr><w:t>见[1]处</w:t>{other}<w:t>后[2]面</w:t></w:r>")
    before = shape(p)
    assert before == [other.strip("<>/ ").split()[0].replace("w:", "")]
    assert superscript_citations(p) == 2
    assert shape(p) == before  # the child was neither lost, copied nor moved
    assert [t for t, flag in marks(p) if flag] == ["[1]", "[2]"]
    assert para_text(p).replace("\t", "").replace("\n", "") == "见[1]处后[2]面"
    # every piece keeps the bold of the run it came from
    assert all(run.find(f"{W}rPr/{W}b") is not None for run in p.iter(W + "r"))


def test_the_non_text_child_goes_with_the_piece_it_followed():
    p = paragraph("<w:r><w:t>见[1]处</w:t><w:tab/><w:t>后</w:t></w:r>")
    superscript_citations(p)
    assert [(t, [c.tag.split("}")[1] for c in run if c.tag != W + "rPr"]) for run in p.iter(W + "r")
            for t in ["".join(x.text for x in run.iter(W + "t"))]] == [("见", ["t"]), ("[1]", ["t"]), ("处后", ["t", "tab", "t"])]


def test_has_citation():
    assert has_citation("研究背景[1]") and not has_citation("研究背景")
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/word_draft/test_text_and_citations.py -q`
Expected: FAIL：收集阶段 `ModuleNotFoundError: No module named 'thesis_format.build.docx_citations'`。

- [ ] **Step 3: 写实现**

```python path=src/thesis_format/build/docx_text.py
"""Edit the text of a paragraph while keeping everything else in it (runs, objects, bookmarks, comment anchors).

Two ways to address text:

* by *character offset* of :func:`thesis_format.analyze.docx_reader.para_text` (a tab or a line break is one
  character): :func:`delete_range`, used for the hand-typed numbers of headings;
* by *segment*: a segment is a stretch of ``w:t`` nodes with nothing between them that ends a text flow
  (no line break, tab, field boundary, picture, note or comment mark). Markers such as bookmarks do not
  end a segment. :func:`style_range` splits runs inside a segment, at text nodes, so a run that also
  holds a tab, a picture or a footnote mark keeps those children, in order, in the piece they follow.

Nothing here moves an element across another one, so bookmarks, comment ranges, hyperlinks and field
results stay exactly where the author put them.
"""
from __future__ import annotations

import copy
from typing import Callable, Iterator

from lxml import etree

from thesis_format.analyze.docx_reader import M, MC, W, text_items
from thesis_format.layout.xmlutil import el, text_run

_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
#: elements that end a text flow: a match for "[1]" must not run across them
_BARRIERS = tuple(W + t for t in ("br", "tab", "cr", "ptab", "fldChar", "instrText", "drawing", "pict", "object",
                                  "footnoteReference", "endnoteReference", "commentReference", "sym", "noBreakHyphen"))
_SKIP = (W + "txbxContent", M + "oMath", MC + "Fallback", W + "pPr", W + "rPr", W + "delText")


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


def insert_text_before_first_text(p: etree._Element, text: str) -> etree._Element:
    """A new plain run right in front of the first piece of text (behind any bookmark start, comment-range start
    or other marker that stands before it), so a range that began in front of the text now includes the new words.
    A paragraph without text gets the run at its start."""
    first = next((node for node, _ in text_items(p) if node.tag == W + "t"), None)
    run = text_run(text)
    if first is None:
        ppr = p.find(W + "pPr")
        p.insert(0 if ppr is None else 1, run)
        return run
    top = first
    while top.getparent() is not p:
        top = top.getparent()
    top.addprevious(run)
    return run


def replace_text(p: etree._Element, new_text: str) -> None:
    """Make the paragraph read ``new_text`` *in place*.

    The first piece of text takes the new words; every other piece is emptied. No node moves, so a
    bookmark around the title still surrounds it, a comment range still spans it, and a hyperlink or
    field result that held the first words still holds them. A paragraph without any text gets a new run.
    """
    items = text_items(p)
    first = next((node for node, _ in items if node.tag == W + "t"), None)
    if first is None:
        delete_range(p, 0, len("".join(text for _, text in items)))
        insert_text_at_start(p, new_text)
        return
    runs = []
    for node, _ in items:
        if node is first:
            set_text(node, new_text)
        elif node.tag == W + "t":
            set_text(node, "")
            runs.append(node.getparent())
        else:
            runs.append(node.getparent())
            node.getparent().remove(node)
    for run in runs:
        if run.getparent() is not None and not _has_content(run):
            run.getparent().remove(run)


# ----- segments of text nodes ------------------------------------------------------------------------

def _field_wrapper(node: etree._Element):
    for ancestor in node.iterancestors():
        if ancestor.tag == W + "fldSimple":
            return ancestor
    return None


def segments(p: etree._Element) -> list[list[etree._Element]]:
    """The ``w:t`` nodes of a paragraph, grouped into stretches without a barrier between them."""
    out: list[list[etree._Element]] = []
    current: list[etree._Element] = []
    key = None

    def walk(node: etree._Element) -> Iterator[etree._Element]:
        for child in node:
            if child.tag in _SKIP:
                continue
            yield child
            yield from walk(child)

    for node in walk(p):
        if node.tag in _BARRIERS:
            current, key = [], None
        elif node.tag == W + "t":
            wrapper = _field_wrapper(node)
            if current and wrapper is not key:
                current = []
            if not current:
                out.append(current)
            current.append(node)
            key = wrapper
    return out


def segment_text(segment: list[etree._Element]) -> str:
    return "".join(t.text or "" for t in segment)


def _tail_into_new_run(run: etree._Element, first_moved: etree._Element | None, tail_text_node: etree._Element | None) -> None:
    """A new run after ``run`` with ``run``'s properties; it takes ``tail_text_node`` (if any) and every child after ``first_moved``."""
    new = el("r")
    rpr = run.find(W + "rPr")
    if rpr is not None:
        new.append(copy.deepcopy(rpr))
    if tail_text_node is not None:
        new.append(tail_text_node)
    if first_moved is not None:
        moving = [first_moved] + list(first_moved.itersiblings())
        for node in moving:
            new.append(node)
    run.addnext(new)


def _boundary(segment: list[etree._Element], offset: int) -> None:
    """Make ``offset`` (a character position in the segment text) the edge of a run."""
    pos = 0
    for t in segment:
        length = len(t.text or "")
        if pos <= offset < pos + length or (t is segment[-1] and offset == pos + length):
            k = offset - pos
            run = t.getparent()
            if k == 0:
                before = [c for c in t.itersiblings(preceding=True) if c.tag != W + "rPr"]
                if before:
                    _tail_into_new_run(run, t, None)
            elif k >= length:
                followers = list(t.itersiblings())
                if followers:
                    _tail_into_new_run(run, followers[0], None)
            else:
                tail = copy.deepcopy(t)
                set_text(tail, (t.text or "")[k:])
                set_text(t, (t.text or "")[:k])
                _tail_into_new_run(run, t.getnext(), tail)
            return
        pos += length


def style_range(p: etree._Element, index: int, lo: int, hi: int, apply: Callable[[etree._Element], bool]) -> int:
    """Call ``apply(run)`` on the runs that hold the characters ``lo <= i < hi`` of segment ``index``.

    Runs are split at the edges first. Returns how many runs ``apply`` changed.
    """
    for offset in (lo, hi):
        _boundary(segments(p)[index], offset)
    pos, changed, seen = 0, 0, []  # the runs are kept in a list: ``id()`` of a proxy that was freed can be reused
    for t in segments(p)[index]:
        length = len(t.text or "")
        run = t.getparent()
        if lo <= pos and pos + length <= hi and length and not any(run is done for done in seen):
            seen.append(run)
            changed += 1 if apply(run) else 0
        pos += length
    return changed


def is_bold_off(node: etree._Element) -> bool:
    return node.get(W + "val", "true").lower() in ("0", "false", "off")


def set_bold(run: etree._Element) -> bool:
    """Make the run bold: ``w:b`` and ``w:bCs`` right after ``w:rStyle``; an explicit ``b=0`` is switched on.

    Returns False when the run already was bold.
    """
    rpr = run.find(W + "rPr")
    if rpr is None:
        rpr = el("rPr")
        run.insert(0, rpr)
    changed = False
    for tag in ("b", "bCs"):
        mark = rpr.find(W + tag)
        if mark is None:
            anchor = rpr.find(W + "rStyle") if tag == "b" else rpr.find(W + "b")
            new = el(tag)
            if anchor is None:
                rpr.insert(0, new)
            else:
                anchor.addnext(new)
            changed = True
        elif is_bold_off(mark):
            mark.attrib.pop(W + "val", None)
            changed = True
    return changed
```

```python path=src/thesis_format/build/docx_citations.py
"""Set the citation marks ``[1]``, ``[1,3-5]``, ``[1]15-19`` of a Word paragraph as superscript.

A mark can be split over several runs ("[2" + "," + "3]"), or hide in a run that also holds a tab or a
footnote mark. So the text of neighbouring ``w:t`` nodes is joined before it is matched (a bookmark in
between does not matter; a line break, a tab, a field boundary, a picture or a note mark does), and
the runs are split at the edges of each mark at text-node level: the other children of a run keep their
order and number. Marks that are already superscript stay as they are. The matching itself is
``layout.citations.split_citations``, the same function the Markdown path uses.
"""
from __future__ import annotations

from lxml import etree

from thesis_format.analyze.docx_reader import W
from thesis_format.build.docx_text import segment_text, segments, style_range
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


def _is_superscript(run: etree._Element) -> bool:
    mark = run.find(f"{W}rPr/{W}vertAlign")
    return mark is not None and mark.get(W + "val") == "superscript"


def _make_superscript(run: etree._Element) -> bool:
    """Set the run as superscript; False (no change) when it already is."""
    if _is_superscript(run):
        return False
    set_vert_align(run, "superscript")
    return True


def _marks(text: str) -> list[tuple[int, int]]:
    out, pos = [], 0
    for piece, is_mark in split_citations(text):
        if is_mark:
            out.append((pos, pos + len(piece)))
        pos += len(piece)
    return out


def _covered_by_superscript(segment: list[etree._Element], lo: int, hi: int) -> bool:
    """Is every text node of the range already in a superscript run? Then nothing is split."""
    pos = 0
    for t in segment:
        length = len(t.text or "")
        if pos < hi and pos + length > lo and not _is_superscript(t.getparent()):
            return False
        pos += length
    return True


def _next_mark(p: etree._Element):
    for index, segment in enumerate(segments(p)):
        for lo, hi in _marks(segment_text(segment)):
            if not _covered_by_superscript(segment, lo, hi):
                return index, lo, hi
    return None


def superscript_citations(p: etree._Element) -> int:
    """Set every citation mark of the paragraph as superscript; return how many runs changed."""
    changed = 0
    while (found := _next_mark(p)) is not None:
        changed += style_range(p, *found, _make_superscript)
    return changed
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_text_and_citations.py -q`
Expected: `28 passed`。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/build/docx_text.py \
  src/thesis_format/build/docx_citations.py \
  tests/word_draft/test_text_and_citations.py
git commit -m "feat(build): edit paragraph text in place and set citation marks as superscript" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 6: 换样式表，清直接格式，处理包

这个任务是 build 的「清理」那一半：

- `docx_clean.replace_styles(doc, profile)`：保存初稿样式，**先解析原稿的有效值**，再调 P2 的 `build_styles` 写配置的整张样式表，再把初稿里配置没有定义的样式放回去（去主题字体，`basedOn`、`next`、`link` 改指向新样式表里的 id，指向已删除样式的去掉）。返回 `StyleMap`：原来的样式 id 对应新样式表里的哪个 id；每个字符样式（沿 `basedOn` 链）说了加粗、斜体、下划线、上下标里的哪几样；每个段落样式带的 `numPr`；run 上能保留哪些字符样式。
- `clean_run`：保留加粗、斜体、下划线、上下标、隐藏文字和 5 类有语义的字符样式；被丢掉的字符样式说过的话写成直接格式，直接写的值压过样式的，显式的「不加粗」`b=0` 保留。`clean_paragraph`：只留样式引用，和（要求时）列表引用——段落自己的，或原来的段落样式带来的（`numId=0` 不算）；文本框里的 run 不碰。`remove_page_breaks`、`clean_note_part`：见「在副本上做的修改」。
- `fix_numbering`：列表定义里的主题字体清掉；列表级别到样式的链接按「原样式 id → 新样式 id」的对应改写，链接到已删除的样式、或到配置生成的样式（它们不编号，留着可能让 Word 给新标题编号）的去掉。
- `docx_package`：`drop_old_parts`（旧页眉页脚和 `stylesWithEffects`）、`drop_unreferenced_relationships`、`verify_package`（所有 `.rels`、各部件自己的关系、内容类型、书签；批注、脚注、尾注的引用在**所有 Word 部件**里查：正文、页眉、页脚、脚注、尾注、批注）。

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
from thesis_format.build.docx_clean import (
    StyleMap, clean_note_part, clean_paragraph, clean_run, fix_numbering, replace_styles,
)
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


def test_an_explicit_not_bold_is_kept_but_an_underline_of_none_and_a_baseline_alignment_are_dropped():
    """"Not bold" says something (the paragraph style may be bold); "no underline" and "baseline" say nothing."""
    run = el('<w:r><w:rPr><w:b w:val="0"/><w:bCs w:val="0"/><w:i w:val="false"/><w:u w:val="none"/><w:vertAlign w:val="baseline"/></w:rPr><w:t>x</w:t></w:r>')
    clean_run(run, style_map())
    assert [(c.tag.split("}")[1], c.get(W + "val")) for c in run.find(W + "rPr")] == [("b", "0"), ("bCs", "0"), ("i", "false")]


def test_what_a_dropped_character_style_said_becomes_direct_formatting():
    styles = style_map()
    styles.effects["sup"] = {"b": True, "i": True, "u": el('<w:u w:val="single"/>'), "vert": "superscript"}
    styles.names["sup"], styles.ids["sup"] = "my superscript", "sup"
    run = el('<w:r><w:rPr><w:rStyle w:val="sup"/><w:sz w:val="40"/></w:rPr><w:t>2</w:t></w:r>')
    clean_run(run, styles)
    assert [c.tag.split("}")[1] for c in run.find(W + "rPr")] == ["b", "bCs", "i", "iCs", "u", "vertAlign"]
    assert run.find(f"{W}rPr/{W}vertAlign").get(W + "val") == "superscript" and run.find(f"{W}rPr/{W}rStyle") is None
    # a direct value beats the style: the style says bold, the run says "not bold"
    run = el('<w:r><w:rPr><w:rStyle w:val="sup"/><w:b w:val="0"/></w:rPr><w:t>2</w:t></w:r>')
    clean_run(run, styles)
    assert run.find(f"{W}rPr/{W}b").get(W + "val") == "0"


def test_a_list_that_the_paragraph_style_numbers_is_written_back_as_a_direct_list_reference():
    doc = Document()
    sheet = doc.styles.element
    sheet.append(parse_xml(f'<w:style {NS} w:type="paragraph" w:styleId="MyList"><w:name w:val="my list"/><w:basedOn w:val="Normal"/>'
                           '<w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="4"/></w:numPr></w:pPr></w:style>'))
    sheet.append(parse_xml(f'<w:style {NS} w:type="paragraph" w:styleId="Child"><w:name w:val="child"/><w:basedOn w:val="MyList"/></w:style>'))
    sheet.append(parse_xml(f'<w:style {NS} w:type="paragraph" w:styleId="Off"><w:name w:val="off"/><w:basedOn w:val="MyList"/>'
                           '<w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style>'))
    styles = replace_styles(doc, load_profile("bigc"))
    for style_id, expected in (("MyList", ("1", "4")), ("Child", ("1", "4"))):
        p = el(f'<w:p><w:pPr><w:pStyle w:val="{style_id}"/></w:pPr><w:r><w:t>项</w:t></w:r></w:p>')
        clean_paragraph(p, "ThesisBody", styles, keep_numbering=True)
        num = p.find(f"{W}pPr/{W}numPr")
        assert (num.find(W + "ilvl").get(W + "val"), num.find(W + "numId").get(W + "val")) == expected, style_id
    p = el('<w:p><w:pPr><w:pStyle w:val="Off"/></w:pPr><w:r><w:t>项</w:t></w:r></w:p>')
    clean_paragraph(p, "ThesisBody", styles, keep_numbering=True)
    assert p.find(f"{W}pPr/{W}numPr") is None  # numId 0 switches the list off
    p = el('<w:p><w:pPr><w:pStyle w:val="MyList"/></w:pPr><w:r><w:t>项</w:t></w:r></w:p>')
    clean_paragraph(p, "Heading1", styles)  # a heading does not keep a list
    assert p.find(f"{W}pPr/{W}numPr") is None


def test_clean_paragraph_does_not_touch_the_runs_of_a_text_box():
    p = el('<w:p><w:r><w:rPr><w:sz w:val="44"/></w:rPr><w:t>外</w:t></w:r><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
           '<w:txbxContent><w:p><w:r><w:rPr><w:sz w:val="40"/><w:color w:val="FF0000"/></w:rPr><w:t>框内</w:t></w:r></w:p></w:txbxContent>'
           '</w:drawing></mc:Choice></mc:AlternateContent></w:r></w:p>')
    clean_paragraph(p, "ThesisBody", style_map())
    inner = [r for r in p.iter(W + "r") if r.find(W + "t") is not None]
    assert inner[0].find(W + "rPr") is None  # the outer run is cleaned
    assert inner[1].find(f"{W}rPr/{W}sz").get(W + "val") == "40" and inner[1].find(f"{W}rPr/{W}color") is not None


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


def test_list_levels_keep_the_link_to_a_style_that_survives_and_lose_links_to_dead_or_generated_styles():
    """A level linked to a generated style (Heading 1) must not stay: left in, Word could number the new headings."""
    doc = _fresh_document()
    numbering = doc.part.numbering_part.element
    levels = list(numbering.iter(W + "lvl"))[:3]
    for level, target in zip(levels, ("MyBody", "Heading1", "Nope")):
        for old in level.findall(W + "pStyle"):
            level.remove(old)
        level.append(parse_xml(f'<w:pStyle {NS} w:val="{target}"/>'))
    fix_numbering(doc, replace_styles(doc, load_profile("bigc")))
    links = [[c.get(W + "val") for c in level.findall(W + "pStyle")] for level in levels]
    assert links == [["MyBody"], [], []]
    assert not [r for r in numbering.iter(W + "rFonts") if r.get(W + "asciiTheme")]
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


def rewrite(src, dst, edits):
    """Copy ``src`` to ``dst`` with ``edits`` ({member name: new bytes, or None to drop it, or a function of the old text})."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename in edits:
                edit = edits[item.filename]
                if edit is None:
                    continue
                zout.writestr(item, edit(zin.read(item.filename).decode()).encode() if callable(edit) else edit)
            else:
                zout.writestr(item, zin.read(item.filename))
        for name, edit in edits.items():
            if name not in zin.namelist() and not callable(edit) and edit is not None:
                zout.writestr(name, edit)
    return dst


def test_the_root_relationships_are_checked_too(make_draft, tmp_path):
    path = rewrite(make_draft(), tmp_path / "root.docx", {"_rels/.rels": lambda x: x.replace("word/document.xml", "word/gone.xml")})
    problems = verify_package(path)
    assert any("_rels/.rels 的关系" in p and "word/gone.xml" in p for p in problems)
    path = rewrite(make_draft(), tmp_path / "root2.docx", {"_rels/.rels": lambda x: x.replace("officeDocument\"", "other\"")})
    assert any("officeDocument" in p for p in verify_package(path))


def test_the_relationships_of_a_vml_part_are_checked_too(make_draft, tmp_path):
    rels = ('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/none.png"/>'
            "</Relationships>")
    path = rewrite(make_draft(), tmp_path / "vml.docx", {"word/drawings/_rels/vmlDrawing1.vml.rels": rels})
    assert any("vmlDrawing1.vml.rels" in p and "word/media/none.png" in p for p in verify_package(path))
    path = rewrite(make_draft(), tmp_path / "vml2.docx", {"word/drawings/_rels/other.vml.rels": rels})
    assert any("other.vml.rels 的主部件" in p for p in verify_package(path))


def test_an_id_in_a_part_needs_a_relationship_in_that_parts_own_file(make_draft, tmp_path):
    vml = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:imagedata o:relid="rId7"/></xml>'
    path = rewrite(make_draft(), tmp_path / "relid.docx", {"word/drawings/vmlDrawing1.vml": vml})
    assert any("vmlDrawing1.vml 里的 relid=rId7" in p for p in verify_package(path))


def test_bookmarks_in_pairs_hyperlink_targets_and_comment_and_note_ids(make_draft, tmp_path):
    draft = make_draft()
    path = rewrite(draft, tmp_path / "bm.docx", {"word/document.xml": lambda x: x.replace('<w:bookmarkEnd w:id="11"/>', "", 1)})
    assert any("书签 11 只有开始或只有结束" in p for p in verify_package(path))
    path = rewrite(draft, tmp_path / "link.docx", {"word/document.xml": lambda x: x.replace('w:name="_Toc1"', 'w:name="_Toc9"')})
    assert any("超链接指向的书签 _Toc1 不存在" in p for p in verify_package(path))
    path = rewrite(draft, tmp_path / "cm.docx", {"word/comments.xml": lambda x: x.replace('w:id="0"', 'w:id="5"')})
    assert any("commentRangeStart 0 在 comments.xml 里没有对应的批注" in p for p in verify_package(path))
    path = rewrite(draft, tmp_path / "cm2.docx", {"word/document.xml": lambda x: x.replace('<w:commentRangeEnd w:id="0"/>', "")})
    assert any("批注 0 的范围只有开始或只有结束" in p for p in verify_package(path))
    path = rewrite(draft, tmp_path / "fn.docx", {"word/footnotes.xml": lambda x: x.replace('w:id="1"', 'w:id="8"')})
    assert any("footnoteReference 1 在 word/footnotes.xml 里没有对应的注释" in p for p in verify_package(path))


def test_comment_and_note_references_are_checked_in_every_part_not_only_the_body(make_draft, tmp_path):
    draft = make_draft()
    run_with = '<w:r><w:commentReference w:id="7"/></w:r>'
    for part in ("word/header1.xml", "word/footer1.xml", "word/footnotes.xml"):
        path = rewrite(draft, tmp_path / "c.docx", {part: lambda x: x.replace("<w:p>", f"<w:p>{run_with}", 1)})
        assert any(f"{part} 里的 commentReference 7 在 comments.xml 里没有对应的批注" in p for p in verify_package(path)), part
    path = rewrite(draft, tmp_path / "range.docx", {"word/footnotes.xml": lambda x: x.replace("<w:p>", '<w:p><w:commentRangeStart w:id="0"/>', 1)})
    assert any("word/footnotes.xml 里批注 0 的范围只有开始或只有结束" in p for p in verify_package(path))
    path = rewrite(draft, tmp_path / "note.docx", {"word/footnotes.xml": lambda x: x.replace("<w:p>", '<w:p><w:r><w:footnoteReference w:id="9"/></w:r>', 1)})
    assert any("word/footnotes.xml 里的 footnoteReference 9 在 word/footnotes.xml 里没有对应的注释" in p for p in verify_package(path))
    path = rewrite(draft, tmp_path / "end.docx", {"word/header2.xml": lambda x: x.replace("<w:p>", '<w:p><w:r><w:endnoteReference w:id="1"/></w:r>', 1)})
    assert any("word/header2.xml 里的 endnoteReference 1 在 word/endnotes.xml 里没有对应的注释" in p for p in verify_package(path))
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/word_draft/test_clean.py tests/word_draft/test_package.py -q`
Expected: FAIL：两个文件在收集阶段都是 `ModuleNotFoundError`（`thesis_format.build.docx_clean`、`thesis_format.build.docx_package`）。

- [ ] **Step 3: 写实现**

```python path=src/thesis_format/build/docx_clean.py
"""Replace the style sheet of a Word draft and clear its direct formatting (spec 6.1).

Paragraph: only the style reference (and, for lists, the numbering reference) survives. A list that
the *paragraph style* numbers is written back as a direct ``numPr``, because the style goes away.
Run: only bold, italic, underline, super/subscript, hidden text and a few character styles survive.
What a dropped character style said about bold, italic, underline and super/subscript is written
as direct formatting first, and an explicit "not bold" stays: these are meaning, not decoration.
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
    generated_ids: set[str] = field(default_factory=set)  # the styles the profile defines (they do not number paragraphs)
    #: original character style id -> what it said (``b``, ``i``, ``u``, ``vert``), along its ``basedOn`` chain
    effects: dict[str, dict] = field(default_factory=dict)
    #: original paragraph style id -> the ``w:numPr`` it carries (own or inherited)
    numbering: dict[str, etree._Element] = field(default_factory=dict)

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


def _inherited(by_id: dict[str, etree._Element], sid: str, pick):
    """The first value ``pick(style)`` finds on the style or, going up the ``basedOn`` chain, on its ancestors."""
    seen: set[str] = set()
    while sid in by_id and sid not in seen:
        seen.add(sid)
        found = pick(by_id[sid])
        if found is not None:
            return found
        based = by_id[sid].find(W + "basedOn")
        sid = based.get(W + "val") if based is not None else ""
    return None


def _character_effects(by_id: dict[str, etree._Element], sid: str) -> dict:
    """Bold, italic, underline and vertical alignment that character style ``sid`` stands for."""
    def flag(tag: str):
        node = _inherited(by_id, sid, lambda st: st.find(f"{W}rPr/{W}{tag}"))
        return None if node is None else _truthy(node)

    underline = _inherited(by_id, sid, lambda st: st.find(f"{W}rPr/{W}u"))
    vert = _inherited(by_id, sid, lambda st: st.find(f"{W}rPr/{W}vertAlign"))
    return {"b": flag("b"), "i": flag("i"),
            "u": copy.deepcopy(underline) if underline is not None and underline.get(W + "val", "single") != "none" else None,
            "vert": vert.get(W + "val") if vert is not None and vert.get(W + "val") in ("superscript", "subscript") else None}


def _list_is_on(num_pr: etree._Element) -> bool:
    num_id = num_pr.find(W + "numId")
    return num_id is not None and num_id.get(W + "val", "0") != "0"


def strip_theme_fonts(root: etree._Element) -> None:
    for fonts in root.iter(W + "rFonts"):
        for attr in _THEME_ATTRS:
            fonts.attrib.pop(W + attr, None)


def replace_styles(doc: Document, profile: Profile) -> StyleMap:
    """Write the profile's style sheet; keep the draft's other styles, rewired and without theme fonts."""
    styles = doc.styles.element
    originals = [copy.deepcopy(s) for s in styles.findall(W + "style")]
    by_id = {s.get(W + "styleId"): s for s in originals}
    build_styles(doc, profile)
    ours = {s.find(W + "name").get(W + "val").lower(): s for s in styles.findall(W + "style")}
    our_ids = {s.get(W + "styleId") for s in ours.values()}
    default_of = {s.get(W + "type"): s.get(W + "styleId") for s in ours.values() if s.get(W + "default") == "1"}
    result = StyleMap(generated_ids=set(our_ids))
    for sid, style in by_id.items():
        if style.get(W + "type") == "character":
            result.effects[sid] = _character_effects(by_id, sid)
        elif style.get(W + "type") == "paragraph":
            numbering = _inherited(by_id, sid, lambda st: st.find(f"{W}pPr/{W}numPr"))
            if numbering is not None and _list_is_on(numbering):
                result.numbering[sid] = copy.deepcopy(numbering)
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
    """Theme fonts out of the list definitions, and the style links of the list levels rewritten.

    A level that was linked to a style of the draft follows the style to its new id. A link to a style
    that is gone, or to one of the generated styles (they number nothing), is removed: left in, it
    could make Word number the generated headings.
    """
    for rel in doc.part.rels.values():
        if rel.is_external or not rel.reltype.endswith("/numbering"):
            continue
        root = rel.target_part.element
        strip_theme_fonts(root)
        for link in list(root.iter(W + "pStyle")):
            if link.getparent().tag != W + "lvl":
                continue
            new = styles.ids.get(link.get(W + "val"))
            if new is None or new in styles.generated_ids:
                link.getparent().remove(link)
            else:
                link.set(W + "val", new)


# ----- run and paragraph properties ----------------------------------------------------------------

def _truthy(node: etree._Element) -> bool:
    return node.get(W + "val", "true").lower() not in _FALSE


def clean_run(run: etree._Element, styles: StyleMap) -> None:
    """Keep bold, italic, underline, super/subscript, hidden text and meaningful character styles.

    What the run's own character style said is written as direct formatting when that style is dropped;
    an explicit "not bold" (``b=0``) stays; a direct value beats the style's.
    """
    old = run.find(W + "rPr")
    new = el("rPr")
    if any(run.find(tag) is not None for tag in _NOTE_MARKS):
        new.append(el("rStyle", val=profile_style_id("footnote_ref")))
    elif old is not None:
        rstyle = old.find(W + "rStyle")
        original = rstyle.get(W + "val", "") if rstyle is not None else ""
        mapped = styles.run_style(original) if rstyle is not None else None
        effects = {} if mapped else styles.effects.get(original, {})
        if mapped:
            new.append(el("rStyle", val=mapped))
        for tag, key in (("b", "b"), ("i", "i")):
            direct = old.find(W + tag)
            if direct is not None:
                new.append(copy.deepcopy(direct))
                complex_script = old.find(W + tag + "Cs")
                if complex_script is not None:
                    new.append(copy.deepcopy(complex_script))
            elif effects.get(key):
                new.append(el(tag))
                new.append(el(tag + "Cs"))
        vanish = old.find(W + "vanish")
        if vanish is not None and _truthy(vanish):
            new.append(copy.deepcopy(vanish))
        underline = old.find(W + "u")
        if underline is not None:
            if underline.get(W + "val", "single") != "none":
                new.append(copy.deepcopy(underline))
        elif effects.get("u") is not None:
            new.append(copy.deepcopy(effects["u"]))
        align = old.find(W + "vertAlign")
        vert = align.get(W + "val") if align is not None else effects.get("vert")
        if vert in ("superscript", "subscript"):
            new.append(el("vertAlign", val=vert))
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
    """Style reference only (plus the list reference when asked); then clean every run.

    The list reference is the paragraph's own ``numPr`` or, when the draft's paragraph style
    numbers the paragraph, that style's ``numPr`` (the style is replaced, the list must stay).
    Runs inside text boxes are not touched (``runs_of`` leaves them out).
    """
    old = p.find(W + "pPr")
    new = el("pPr", el("pStyle", val=style_id))
    if keep_numbering:
        numbering = old.find(W + "numPr") if old is not None else None
        if numbering is None and old is not None:
            original = old.find(W + "pStyle")
            numbering = styles.numbering.get(original.get(W + "val", "")) if original is not None else None
        if numbering is not None and _list_is_on(numbering):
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


def _owner_of(rels_name: str) -> str:
    """"word/_rels/document.xml.rels" -> "word/document.xml"; the root "_rels/.rels" -> "" (the package itself)."""
    folder, base = posixpath.split(posixpath.dirname(rels_name))  # ("word", "_rels")
    owner = base[: -len(".rels")] if base.endswith(".rels") else base
    return posixpath.join(folder, owner) if owner else ""


def _read_relationships(z: zipfile.ZipFile, names: set[str], problems: list[str]) -> dict[str, dict[str, tuple[str, str, bool]]]:
    """Every ``.rels`` file of the package (the root one and the ones of VML and other parts included)."""
    found: dict[str, dict[str, tuple[str, str, bool]]] = {}
    for rels_name in sorted(n for n in names if n.endswith(".rels")):
        owner = posixpath.join(posixpath.dirname(posixpath.dirname(rels_name)), posixpath.basename(rels_name)[: -len(".rels")])
        owner = owner.lstrip("/") if rels_name != "_rels/.rels" else ""
        if owner and owner not in names:
            problems.append(f"{rels_name} 的主部件 {owner} 不存在")
        folder = posixpath.dirname(owner)
        out = {}
        try:
            root = etree.fromstring(z.read(rels_name))
        except etree.XMLSyntaxError:
            problems.append(f"{rels_name} 不是合法的 XML")
            continue
        for rel in root.findall(_PKG + "Relationship"):
            external = rel.get("TargetMode") == "External"
            target = rel.get("Target", "")
            if not external:
                target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
                if target not in names:
                    problems.append(f"{rels_name} 的关系 {rel.get('Id')} 指向不存在的部件 {target}")
            out[rel.get("Id")] = (rel.get("Type"), target, external)
        found[owner] = out
    if "_rels/.rels" not in names or not any(t.endswith("/officeDocument") for t, _, _ in found.get("", {}).values()):
        problems.append("根关系 _rels/.rels 里没有指向主文档的 officeDocument 关系")
    return found


def _check_anchors(roots: dict[str, etree._Element], problems: list[str]) -> None:
    """Bookmarks come in pairs, a hyperlink's anchor exists, comment and note ids point at real comments and notes."""
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    for name, root in roots.items():
        starts = [b.get(W + "id") for b in root.iter(W + "bookmarkStart")]
        ends = [b.get(W + "id") for b in root.iter(W + "bookmarkEnd")]
        for bookmark_id in sorted(set(starts) ^ set(ends)):
            problems.append(f"{name} 里的书签 {bookmark_id} 只有开始或只有结束")
        if len(starts) != len(set(starts)):
            problems.append(f"{name} 里有重复的书签 id")
    document = roots.get("word/document.xml")
    if document is None:
        return
    names = {b.get(W + "name") for b in document.iter(W + "bookmarkStart")}
    for link in document.iter(W + "hyperlink"):
        anchor = link.get(W + "anchor")
        if anchor and anchor not in names:
            problems.append(f"超链接指向的书签 {anchor} 不存在")
    comments = roots.get("word/comments.xml")
    comment_ids = {c.get(W + "id") for c in comments.iter(W + "comment")} if comments is not None else set()
    note_ids = {}
    for part, kind in (("word/footnotes.xml", "footnote"), ("word/endnotes.xml", "endnote")):
        notes = roots.get(part)
        note_ids[kind] = {n.get(W + "id") for n in notes} if notes is not None else set()
    # the references are looked for in every Word part: the body, the notes, the headers and the footers
    for name, root in roots.items():
        used = {tag: {n.get(W + "id") for n in root.iter(W + tag)} for tag in ("commentRangeStart", "commentRangeEnd", "commentReference")}
        for tag, ids in used.items():
            for missing in sorted(ids - comment_ids):
                problems.append(f"{name} 里的 {tag} {missing} 在 comments.xml 里没有对应的批注")
        if name != "word/comments.xml":
            for start_only in sorted(used["commentRangeStart"] ^ used["commentRangeEnd"]):
                problems.append(f"{name} 里批注 {start_only} 的范围只有开始或只有结束")
        for kind in ("footnote", "endnote"):
            refs = {n.get(W + "id") for n in root.iter(W + kind + "Reference")}
            for missing in sorted(refs - note_ids[kind]):
                problems.append(f"{name} 里的 {kind}Reference {missing} 在 word/{kind}s.xml 里没有对应的注释")


def verify_package(path: Path) -> list[str]:
    """Problems of a saved package (empty when it is consistent).

    All relationship files are read, the root one and those of VML and other parts included: every
    internal target exists, every ``r:id`` / ``r:embed`` / ``o:relid`` used in a part has a relationship
    in *that* part's file, every Word part has its own content type, and every override names a
    part that exists. Then the anchors: bookmarks in pairs, hyperlink targets, comment and note ids.
    """
    problems: list[str] = []
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        if "[Content_Types].xml" not in names:
            return ["缺少 [Content_Types].xml"]
        relationships = _read_relationships(z, names, problems)
        roots: dict[str, etree._Element] = {}
        for name in sorted(names):
            if name.endswith(".rels") or name.startswith("[") or not name.endswith((".xml", ".vml")):
                continue
            try:
                root = etree.fromstring(z.read(name))
            except etree.XMLSyntaxError:
                if name.endswith(".xml"):
                    problems.append(f"{name} 不是合法的 XML")
                continue
            roots[name] = root
            rels = relationships.get(name, {})
            for node in root.iter():
                for key, value in node.attrib.items():
                    ns = etree.QName(key).namespace
                    if ns == R_NS or (ns == O_NS and etree.QName(key).localname == "relid"):
                        if value not in rels:
                            problems.append(f"{name} 里的 {etree.QName(key).localname}={value} 没有对应的关系")
        _check_anchors({n: r for n, r in roots.items() if n.startswith("word/")}, problems)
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
Expected: `23 passed`。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/build/docx_clean.py \
  src/thesis_format/build/docx_package.py \
  tests/word_draft/test_clean.py \
  tests/word_draft/test_package.py
git commit -m "feat(build): replace the style sheet and clear direct formatting of a Word draft copy" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 7: 标题、参考文献、公式、表格的就地排版

`docx_blocks.py` 里每个函数处理一种角色，直接改传进来的元素。文字一律在原来的范围里改（`docx_text`），不删光重写，所以书签、批注范围、超链接、域结果留在原处。

- `renumber_heading`：去掉手写编号，写上生成的编号，**新编号放在原书签范围里面**（`_Toc` 书签仍然包住完整的标题）；`retitle`：固定标题的文字（在原范围里替换）；`split_appendix_title`：把「附录A 标题」这个段落变成「标题」段落（切掉前面的「附录A」），标题里的超链接、书签、批注跟着它。
- `format_reference`：按 `[n]` 的位数选 `ThesisReference1/2/3`，写 `[n]`、制表符、正文。
- `bold_keywords_label`：只有「关键词：」「Keywords:」加粗；在第一段有文字的文本里找标签，前面有书签、域、图片都不影响；标签原来是 `b=0` 的会真的变粗。
- **一行公式加编号怎么识别、怎么套 equation 版式**：识别在 analyze 里做（段落只有公式节点加一个 `(n)` 样的编号），这里再确认一次结构（`equation_parts`）：**恰好一个公式节点**，其余只有空格、制表符的纯文字 run、公式**后面**的一个编号（`(2-1)`、`（2-1）`、`(3)`、`(A-1)`、`(2.1)`），和书签、批注范围。结构确认后 `layout_equation` 才重排：套 `ThesisEquation` 样式（它在 P2 的样式表里带居中制表位 75 mm、右对齐制表位 150 mm，单倍行距），删掉空白 run，在公式前放一个制表符，公式和编号之间放一个制表符，半角编号改成全角括号；节点都不搬家，书签、批注范围留在原处。点号写法 `(2.1)` 不改写（正文里的「式(2.1)」不会跟着变），给警告「编号格式与学校要求的（2-1）不同，请统一」。结构不符（有域、脚注标记、第二个公式、公式前有文字、编号在公式前）只套样式、给警告、段落原样保留。段落只有 `m:oMathPara` 时只套样式。
- `wide_equation_table`：能估出宽度的 OMML 公式（`omml_width_mm`，按符号数估）超过 `equation.wide_threshold` 时，按设计 §7 改成 P2 的无边框三列表格（空、公式、编号）；公式和书签、批注范围进中间格；返回 `(表格, 警告)`，点号编号的警告随结果传回。公式对象（MathType）没有文字可数，`omml_width_mm` 返回 None，build 汇总成一条「需人工核对」的警告。
- `restyle_equation_table`：公式本来就排在单行表格里（公式格、编号格）时，**先校验结构**（一行、两三格、公式节点总数恰好一个且不在最后一格、编号格里只有纯文字的编号；同一段里两个公式也不行），通过才去边框、套 `ThesisEquationCell`、`ThesisEquationNumber`、编号改全角；不通过就不动并警告。`has_formula`：`equation` 角色的块里必须有公式。
- `header_row_count`、`restyle_table`：三线表，见上面的表。边框线宽直接用 P2 `layout/tables.py` 里的 `_boundaries`、`_edge`，所以和 Markdown 路线是同一套线宽。只改设计 §6.1 列的东西，其余（浮动定位、缩进、底纹、行上原有的 `cantSplit`）保留。
- `wide_pictures`、`floating_pictures`：只量 `wp:inline` 的宽度，文本框不算图片；浮动图片单独计数。

**Files:**
- Create: `src/thesis_format/build/docx_blocks.py`
- Create: `tests/word_draft/test_blocks.py`
- Test: `tests/word_draft/test_blocks.py`

- [ ] **Step 1: 写失败的测试**

```python path=tests/word_draft/test_blocks.py
import pytest
from docx.oxml import parse_xml
from docx_samples import NS, omath

from thesis_format.analyze.docx_reader import M, W, para_text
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
BOOKMARK = '<w:bookmarkStart w:id="1" w:name="b"/><w:bookmarkEnd w:id="1"/>'


def tags(node) -> list[str]:
    return [c.tag.split("}")[1] for c in node]


# ----- headings, titles, references, keywords -----------------------------------------------------

def test_renumber_heading_replaces_the_hand_typed_number_and_returns_it():
    p = p_of(run("第"), run("二章  "), run("方法 设计"))
    assert blocks.renumber_heading(p, 1, "第2章", "  ") == ("第二章", "方法 设计")
    assert para_text(p) == "第2章  方法 设计"
    p = p_of(run("研究内容"))
    assert blocks.renumber_heading(p, 2, "1.2", "  ") == ("", "研究内容") and para_text(p) == "1.2  研究内容"


def test_the_new_number_goes_inside_the_bookmark_that_surrounds_the_title():
    """A contents entry or a REF field points at the bookmark: it has to cover the whole heading, number included."""
    p = p_of('<w:bookmarkStart w:id="1" w:name="_Toc1"/>', run("第二章  "), run("方法设计"), '<w:bookmarkEnd w:id="1"/>')
    blocks.renumber_heading(p, 1, "第2章", "  ")
    kids = [c for c in p if c.tag != W + "pPr"]
    inside = "".join(para_text(c) for c in kids[1:-1])
    assert kids[0].tag == W + "bookmarkStart" and kids[-1].tag == W + "bookmarkEnd" and inside == "第2章  方法设计"
    q = p_of('<w:bookmarkStart w:id="2" w:name="b"/>', '<w:commentRangeStart w:id="0"/>', run("研究背景"), '<w:commentRangeEnd w:id="0"/>', '<w:bookmarkEnd w:id="2"/>')
    blocks.renumber_heading(q, 2, "1.1", "  ")
    assert [c.tag.split("}")[1] for c in q] == ["bookmarkStart", "commentRangeStart", "r", "r", "commentRangeEnd", "bookmarkEnd"]
    assert para_text(q) == "1.1  研究背景"


def test_retitle_makes_the_text_exact_and_keeps_every_anchor_where_it_was():
    p = p_of('<w:bookmarkStart w:id="1" w:name="a"/>', '<w:commentRangeStart w:id="0"/>', run("致  谢"),
             '<w:commentRangeEnd w:id="0"/>', '<w:bookmarkEnd w:id="1"/>')
    blocks.retitle(p, "致谢")
    assert para_text(p) == "致谢"
    assert tags(p) == ["bookmarkStart", "commentRangeStart", "r", "commentRangeEnd", "bookmarkEnd"]


def test_a_reference_keeps_its_own_number_gets_label_and_tab_and_the_tier_style():
    p = p_of(run("[12] 张三. 题名[J]. 期刊, 2020."))
    assert blocks.format_reference(p, PROFILE, STYLES, fallback=7) == 12
    assert p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisReference2"  # 10..99
    assert tags(p) == ["pPr", "r", "r", "r"] and para_text(p) == "[12]\t张三. 题名[J]. 期刊, 2020."
    q = p_of(run("没有手写编号的条目"))
    assert blocks.format_reference(q, PROFILE, STYLES, fallback=3) == 3
    assert para_text(q) == "[3]\t没有手写编号的条目" and q.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisReference1"


def label_marks(p) -> list[tuple[str, bool]]:
    return [(para_text(r_), r_.find(f"{W}rPr/{W}b") is not None) for r_ in p.iter(W + "r") if para_text(r_)]


def test_only_the_keyword_label_is_bold():
    p = p_of(run("关键词："), run("深度学习；检测"))
    blocks.bold_keywords_label(p)
    assert label_marks(p) == [("关键词：", True), ("深度学习；检测", False)]
    q = p_of(run("Keywords: a; b"))
    blocks.bold_keywords_label(q)
    assert label_marks(q) == [("Keywords:", True), (" a; b", False)]


def test_the_keyword_label_is_found_behind_a_bookmark_a_field_and_a_picture():
    for before in (BOOKMARK, '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> X </w:instrText></w:r>'
                   '<w:r><w:fldChar w:fldCharType="end"/></w:r>', "<w:r><w:drawing/></w:r>"):
        p = p_of(before, run("关键"), run("词：甲；乙"))
        blocks.bold_keywords_label(p)
        assert label_marks(p) == [("关键", True), ("词：", True), ("甲；乙", False)], before


def test_the_appendix_title_paragraph_keeps_its_own_content_when_the_label_is_cut_off():
    p = p_of('<w:bookmarkStart w:id="1" w:name="a"/>', run("附录A  "), '<w:hyperlink r:id="rId5"><w:r><w:t>网络参数</w:t></w:r></w:hyperlink>',
             '<w:bookmarkEnd w:id="1"/>')
    assert blocks.split_appendix_title(p) == ("A", "网络参数")
    assert para_text(p) == "网络参数" and p.find(W + "hyperlink") is not None and tags(p) == ["bookmarkStart", "hyperlink", "bookmarkEnd"]


# ----- equations -----------------------------------------------------------------------------------

def test_a_formula_with_a_half_width_number_becomes_tab_formula_tab_full_width_number():
    p = p_of(TAB, run(" "), omath(), run("(2-1)"))
    assert blocks.layout_equation(p, PROFILE, STYLES) == []
    assert p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisEquation"
    assert tags(p) == ["pPr", "r", "oMath", "r", "r"]
    assert [para_text(c) for c in p if c.tag == W + "r"] == ["\t", "\t", "（2-1）"]


def test_the_bookmarks_and_comment_ranges_around_a_formula_stay_where_they_are():
    p = p_of('<w:bookmarkStart w:id="1" w:name="b"/>', '<w:commentRangeStart w:id="0"/>', omath(), run("(2-1)"),
             '<w:commentRangeEnd w:id="0"/>', '<w:bookmarkEnd w:id="1"/>')
    assert blocks.layout_equation(p, PROFILE, STYLES) == []
    assert tags(p) == ["pPr", "bookmarkStart", "commentRangeStart", "r", "oMath", "r", "r", "commentRangeEnd", "bookmarkEnd"]


def test_a_formula_without_a_number_only_gets_the_leading_tab():
    p = p_of(omath())
    assert blocks.layout_equation(p, PROFILE, STYLES) == []
    assert tags(p) == ["pPr", "r", "oMath"]


def test_a_display_formula_paragraph_only_gets_the_style():
    p = p_of("<m:oMathPara><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>")
    assert blocks.layout_equation(p, PROFILE, STYLES) == []
    assert tags(p) == ["pPr", "oMathPara"]


def test_a_number_written_with_a_dot_is_kept_and_reported_not_rewritten():
    p = p_of(omath(), run("(2.1)"))
    warnings = blocks.layout_equation(p, PROFILE, STYLES)
    assert len(warnings) == 1 and "(2.1) 用的是点号" in warnings[0] and "（2-1）" in warnings[0]
    assert para_text(p) == "\t\t(2.1)"  # the number is exactly what the author typed


@pytest.mark.parametrize("number, expected", [("(2-1)", "（2-1）"), ("（2-1）", "（2-1）"), ("(3)", "（3）"), ("(A-1)", "（A-1）"),
                                              ("( 2 - 1 )", "（2-1）")])
def test_number_text_writes_full_width_brackets(number, expected):
    assert blocks.number_text(number.replace(" ", "")) == (expected.replace(" ", ""), None)


def test_a_structure_that_is_not_one_formula_and_one_number_is_left_alone_with_a_warning():
    field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ eq </w:instrText></w:r>' \
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
    cases = {
        "a field": p_of(omath(), run("("), field, run(")")),
        "two formulas": p_of(omath(), run("和"), omath(), run("(1)")),
        "text before the formula": p_of(run("见"), omath(), run("(1)")),
        "text that is no number": p_of(omath(), run("其中 x 为变量")),
        "number before formula": p_of(run("(1)"), omath()),
        "a note mark": p_of(omath(), "<w:r><w:footnoteReference w:id='1'/></w:r>"),
    }
    for name, p in cases.items():
        before = [c.tag for c in p]
        before_text = para_text(p)
        warnings = blocks.layout_equation(p, PROFILE, STYLES)
        assert len(warnings) == 1 and "结构不是" in warnings[0], name
        assert [c.tag for c in p if c.tag != W + "pPr"] == before and para_text(p) == before_text, name
        assert p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisEquation", name


def test_equation_parts_reads_the_structure():
    parts = blocks.equation_parts(p_of(TAB, omath(), TAB, run("("), run("2-1"), run(")"), BOOKMARK))
    assert parts.number == "(2-1)" and len(parts.blanks) == 2 and len(parts.number_runs) == 3 and len(parts.anchors) == 2
    assert blocks.equation_parts(p_of(run("没有公式"))) is None


def test_has_formula_looks_at_paragraphs_and_tables():
    assert blocks.has_formula(p_of(omath())) and not blocks.has_formula(p_of(run("只有文字")))
    assert blocks.has_formula(el(f"<w:tbl><w:tr><w:tc><w:p>{omath()}</w:p></w:tc></w:tr></w:tbl>"))


def test_omml_width_is_estimated_but_an_equation_object_has_no_width():
    narrow = p_of(omath("<m:r><m:t>x=1</m:t></m:r>"))
    wide = p_of(omath("<m:r><m:t>" + "x" * 40 + "</m:t></m:r>"))
    assert blocks.omml_width_mm(narrow, PROFILE) < PROFILE.equation.wide_threshold.mm() < blocks.omml_width_mm(wide, PROFILE)
    ole = p_of('<w:r><w:object><o:OLEObject ProgID="Equation.DSMT4"/></w:object></w:r>')
    assert blocks.omml_width_mm(ole, PROFILE) is None


def test_a_wide_formula_goes_into_the_borderless_three_column_table_with_its_anchors():
    p = p_of('<w:bookmarkStart w:id="1" w:name="b"/>', TAB, omath("<m:r><m:t>" + "x" * 40 + "</m:t></m:r>"), TAB, run("(2-1)"),
             '<w:bookmarkEnd w:id="1"/>', ppr='<w:pPr><w:pStyle w:val="ThesisEquation"/></w:pPr>')
    table, warnings = blocks.wide_equation_table(p, PROFILE, STYLES)
    assert warnings == []
    cells = table.findall(f"{W}tr/{W}tc")
    assert len(cells) == 3 and [len(c.findall(f"{W}p")) for c in cells] == [1, 1, 1]
    middle = cells[1].find(W + "p")
    assert tags(middle) == ["pPr", "bookmarkStart", "oMath", "bookmarkEnd"]
    assert para_text(cells[2]) == "（2-1）" and para_text(cells[0]) == ""
    assert [b.get(W + "val") for b in table.find(f"{W}tblPr/{W}tblBorders")] == ["nil"] * 6


def test_a_wide_formula_with_a_dotted_number_keeps_the_number_and_hands_the_warning_back():
    p = p_of(TAB, omath("<m:r><m:t>" + "x" * 40 + "</m:t></m:r>"), TAB, run("(2.1)"), ppr='<w:pPr><w:pStyle w:val="ThesisEquation"/></w:pPr>')
    table, warnings = blocks.wide_equation_table(p, PROFILE, STYLES)
    assert para_text(table.findall(f"{W}tr/{W}tc")[2]) == "(2.1)" and len(warnings) == 1 and "点号" in warnings[0]


def test_a_wide_formula_that_is_not_a_plain_formula_and_number_is_not_turned_into_a_table():
    p = p_of(omath(), run("其中 x 为变量"), ppr='<w:pPr><w:pStyle w:val="ThesisEquation"/></w:pPr>')
    assert blocks.wide_equation_table(p, PROFILE, STYLES) is None
    assert para_text(p) == "其中 x 为变量" and p.find(M + "oMath") is not None


def eq_table(*cells: str):
    inner = "".join(f"<w:tc><w:tcPr><w:tcW w:w='100' w:type='dxa'/></w:tcPr><w:p>{c}</w:p></w:tc>" for c in cells)
    return el(f"<w:tbl><w:tblPr><w:tblStyle w:val='TableGrid'/></w:tblPr><w:tblGrid/><w:tr>{inner}</w:tr></w:tbl>")


def test_an_equation_table_loses_its_borders_and_the_last_cell_is_the_number():
    tbl = eq_table("", omath(), run("(2-1)"))
    assert blocks.restyle_equation_table(tbl, PROFILE, STYLES) == []
    assert tbl.find(f".//{W}tblStyle") is None
    assert [b.get(W + "val") for b in tbl.find(f"{W}tblPr/{W}tblBorders")] == ["nil"] * 6
    styles = [p.find(f"{W}pPr/{W}pStyle").get(W + "val") for p in tbl.iter(W + "p")]
    assert styles == ["ThesisEquationCell", "ThesisEquationCell", "ThesisEquationNumber"]
    assert para_text(list(tbl.iter(W + "p"))[-1]) == "（2-1）"


def test_a_table_that_only_looks_like_an_equation_table_is_left_alone():
    field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
    for name, tbl in {
        "text in the number cell": eq_table("", omath(), run("见式（2-1）")),
        "a field number": eq_table("", omath(), run("(") + field + run(")")),
        "formula in the last cell": eq_table("", run("(2-1)"), omath()),
        "four cells": eq_table("", "", omath(), run("(1)")),
        "two formulas": eq_table(omath(), omath(), run("(1)")),
        "two formulas in one paragraph": eq_table("", omath() + omath(), run("(1)")),
    }.items():
        before = tbl.find(f"{W}tblPr/{W}tblStyle")
        warnings = blocks.restyle_equation_table(tbl, PROFILE, STYLES)
        assert len(warnings) == 1 and "没有改动" in warnings[0], name
        assert tbl.find(f"{W}tblPr/{W}tblStyle") is before and tbl.find(f".//{W}pStyle") is None, name


# ----- tables --------------------------------------------------------------------------------------

def cell(text="", *, span=0, merge=None):
    pr = (f'<w:gridSpan w:val="{span}"/>' if span else "") + ('<w:vMerge w:val="restart"/>' if merge == "restart" else "<w:vMerge/>" if merge else "")
    return f"<w:tc><w:tcPr>{pr}</w:tcPr><w:p>{run(text) if text else ''}</w:p></w:tc>"


def table(*rows: str, marked: int = 0, tblpr: str = "<w:tblStyle w:val='TableGrid'/><w:tblInd w:w='108' w:type='dxa'/>"):
    out = []
    for n, row in enumerate(rows):
        trpr = "<w:trPr><w:tblHeader/></w:trPr>" if n < marked else ""
        out.append(f"<w:tr>{trpr}{row}</w:tr>")
    return el(f"<w:tbl><w:tblPr>{tblpr}</w:tblPr><w:tblGrid/>{''.join(out)}</w:tbl>")


@pytest.mark.parametrize("rows, marked, expected", [
    ([cell("a") + cell("b"), cell("1") + cell("2"), cell("3") + cell("4")], 0, 1),
    ([cell("a") + cell("b"), cell("1") + cell("2"), cell("3") + cell("4")], 2, 2),
    ([cell("类", merge="restart") + cell("数", span=2), cell(merge="continue") + cell("训") + cell("测"), cell("x") + cell("1") + cell("2")], 0, 2),
    ([cell("类", merge="restart") + cell("b"), cell(merge="continue") + cell("c"), cell(merge="continue") + cell("d"), cell("x") + cell("1")], 0, 3),
    ([cell("数", span=2), cell("训") + cell("测")], 0, 1),  # a table of two rows keeps at least one body row
    # a row that spans columns is not a header unless the row below it has the sub-headings
    ([cell("a") + cell("b"), cell("合计", span=2), cell("1") + cell("2")], 0, 1),
    ([cell("a") + cell("b") + cell("c"), cell("1") + cell("2", span=2), cell("3") + cell("4") + cell("5")], 0, 1),
])
def test_header_row_count(rows, marked, expected):
    assert blocks.header_row_count(table(*rows, marked=marked)) == expected


def test_restyle_table_makes_a_three_line_table_and_keeps_merges_text_and_the_rest():
    tbl = table(cell("类", merge="restart") + cell("数", span=2), cell(merge="continue") + cell("训") + cell("测"),
                cell("x") + cell("1") + cell("2"), cell("y") + cell("3") + cell("4"))
    assert blocks.restyle_table(tbl, PROFILE, STYLES) == 2
    props = tbl.find(W + "tblPr")
    assert tags(props) == ["jc", "tblInd", "tblBorders"] and props.find(W + "jc").get(W + "val") == "center"  # tblStyle gone, indent kept
    borders = {b.tag.split("}")[1]: (b.get(W + "val"), b.get(W + "sz")) for b in props.find(W + "tblBorders")}
    assert borders["top"] == ("single", "12") and borders["bottom"] == ("single", "12") and borders["left"][0] == "nil"

    def edges(row, col):
        tcpr = tbl.findall(W + "tr")[row].findall(W + "tc")[col].find(W + "tcPr")
        return {b.tag.split("}")[1]: b.get(W + "val") + (b.get(W + "sz") or "") for b in tcpr.find(W + "tcBorders")}

    assert edges(0, 0)["top"] == "single12" and edges(0, 0)["bottom"] == "nil"
    assert edges(1, 1)["bottom"] == "single6" and edges(1, 1)["top"] == "nil"  # header rule under the last header row
    assert edges(3, 0)["bottom"] == "single12" and edges(2, 0)["top"] == "single6"
    # only the header rows get a trPr (tblHeader); no cantSplit is forced
    assert [tr.find(W + "trPr") is not None and tags(tr.find(W + "trPr")) for tr in tbl.findall(W + "tr")] == [["tblHeader"]] * 2 + [False] * 2
    assert [tags(tc.find(W + "tcPr")) for tc in tbl.findall(f"{W}tr")[0].findall(W + "tc")] == [
        ["vMerge", "tcBorders", "vAlign"], ["gridSpan", "tcBorders", "vAlign"]]
    assert [para_text(p) for p in tbl.iter(W + "p")] == ["类", "数", "", "训", "测", "x", "1", "2", "y", "3", "4"]
    assert {p.find(f"{W}pPr/{W}pStyle").get(W + "val") for p in tbl.iter(W + "p")} == {"TableText"}


def test_a_floating_table_keeps_its_position_and_an_existing_cant_split_and_shading():
    tbl = table(cell("a") + cell("b"), cell("1") + cell("2"),
                tblpr="<w:tblpPr w:leftFromText='180' w:vertAnchor='text' w:tblpY='1'/><w:shd w:val='clear' w:fill='EEEEEE'/>")
    tbl.find(W + "tr").insert(0, parse_xml(f"<w:trPr {NS}><w:cantSplit/></w:trPr>"))
    blocks.restyle_table(tbl, PROFILE, STYLES)
    props = tbl.find(W + "tblPr")
    assert tags(props) == ["tblpPr", "tblBorders", "shd"] and props.find(W + "jc") is None
    assert tags(tbl.find(f"{W}tr/{W}trPr")) == ["cantSplit", "tblHeader"]  # schema order, and nothing forced on the other rows
    assert tbl.findall(W + "tr")[1].find(W + "trPr") is None


def test_the_paragraphs_in_a_text_box_inside_a_table_cell_keep_their_style():
    box = '<w:r><w:drawing><w:txbxContent><w:p><w:pPr><w:pStyle w:val="Mine"/></w:pPr><w:r><w:t>框</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r>'
    tbl = el(f"<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p>{run('甲')}{box}</w:p></w:tc></w:tr><w:tr><w:tc><w:p>{run('乙')}</w:p></w:tc></w:tr></w:tbl>")
    blocks.restyle_table(tbl, PROFILE, STYLES)
    assert [p.find(f"{W}pPr/{W}pStyle").get(W + "val") for p in tbl.iter(W + "p")] == ["TableText", "Mine", "TableText"]


def test_only_inline_pictures_are_measured_and_floating_ones_are_counted_separately():
    inline = lambda mm: f'<w:r><w:drawing><wp:inline><wp:extent cx="{int(mm * 36000)}" cy="100"/></wp:inline></w:drawing></w:r>'  # noqa: E731
    anchor = '<w:r><w:drawing><wp:anchor><wp:extent cx="9000000" cy="100"/></wp:anchor></w:drawing></w:r>'
    box = ('<w:r><w:drawing><wp:inline><wp:extent cx="9000000" cy="1"/></wp:inline><w:txbxContent><w:p><w:r><w:drawing><wp:inline>'
           '<wp:extent cx="9000000" cy="1"/></wp:inline></w:drawing></w:r></w:p></w:txbxContent></w:drawing></w:r>')
    assert blocks.wide_pictures(p_of(inline(100)), PROFILE) == []
    assert [round(w) for w in blocks.wide_pictures(p_of(inline(100), inline(200), anchor, box), PROFILE)] == [200]
    assert blocks.floating_pictures(p_of(inline(100), anchor)) == 1 and blocks.floating_pictures(p_of(box)) == 0
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/word_draft/test_blocks.py -q`
Expected: FAIL：收集阶段 `ImportError: cannot import name 'docx_blocks' from 'thesis_format.build'`。

- [ ] **Step 3: 写实现**

```python path=src/thesis_format/build/docx_blocks.py
"""Block-level formatting of a Word draft copy: headings, references, equations, tables, pictures.

Every function changes the paragraph or table in place and leaves its content (text, pictures,
formulas, objects, fields, bookmarks, comment anchors) where it is. Text is changed inside its
own range (``docx_text``), never by deleting a paragraph's content and writing it again.
"""
from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from typing import Optional

from lxml import etree

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_reader import M, W, WP, formula_children, in_textbox, is_text_box, norm, para_text
from thesis_format.build.docx_clean import StyleMap, clean_paragraph
from thesis_format.build.docx_text import (
    delete_range, insert_text_before_first_text, replace_text, segment_text, segments, set_bold, style_range,
)
from thesis_format.layout.equations import _cell, _no_border_table
from thesis_format.layout.styles import reference_style_id, style_id
from thesis_format.layout.tables import _boundaries, _edge
from thesis_format.layout.xmlutil import el, tab_run, text_run
from thesis_format.profile import Profile

#: children of a paragraph that mark a place or a range and have no text of their own
_ANCHORS = {"bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "proofErr", "permStart", "permEnd"}


# ----- headings and titles -------------------------------------------------------------------------

def renumber_heading(p: etree._Element, level: int, label: str, separator: str) -> tuple[str, str]:
    """Replace the hand-typed number of a heading by ``label`` + ``separator``.

    Returns ``(the hand-typed number or "", the heading text without any number)``.
    """
    text = para_text(p)
    number, rest = pat.strip_heading_number(text, level)
    delete_range(p, 0, len(text) - len(rest))
    insert_text_before_first_text(p, f"{label}{separator}")  # inside the bookmark that surrounds the title
    return number, rest.strip()


def retitle(p: etree._Element, text: str) -> None:
    """A fixed title (参考文献, 致谢, 结论): the text is exactly ``text``, written inside the old range."""
    replace_text(p, text)


def split_appendix_title(p: etree._Element) -> tuple[str, str]:
    """Turn the paragraph "附录A 标题" into the paragraph "标题" (the label is cut off); returns ``(letter, title)``.

    The paragraph itself becomes the title, so a hyperlink, bookmark or comment in the title stays with it.
    """
    text = para_text(p)
    match = pat.APPENDIX_RE.match(text.strip())
    lead = len(text) - len(text.lstrip())
    delete_range(p, 0, lead + match.start(2))
    return match.group(1), match.group(2).strip()


# ----- keywords ------------------------------------------------------------------------------------

def bold_keywords_label(p: etree._Element) -> None:
    """"关键词：" / "Keywords:" in bold (the rest of the line is not).

    The label is found in the first stretch of text that has any (a bookmark or a field in front of it
    does not shift it), and only that range is split out of its runs.
    """
    for index, segment in enumerate(segments(p)):
        text = segment_text(segment)
        if not text.strip():
            continue
        lead = len(text) - len(text.lstrip())
        match = pat.KEYWORDS_RE.match(text.lstrip()) or pat.KEYWORDS_EN_RE.match(text.lstrip())
        if match:
            style_range(p, index, lead, lead + match.end(), set_bold)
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

@dataclass
class EquationParts:
    """A paragraph that is one formula and (maybe) its number: ``blanks formula blanks number``."""

    formula: etree._Element
    blanks: list[etree._Element] = field(default_factory=list)  # runs of nothing but spaces and tabs
    number_runs: list[etree._Element] = field(default_factory=list)  # runs after the formula
    number: str = ""  # their text without blanks
    anchors: list[etree._Element] = field(default_factory=list)  # bookmarks, comment ranges


def _plain_text_run(node: etree._Element) -> bool:
    return node.tag == W + "r" and all(c.tag in (W + "rPr", W + "t", W + "tab") for c in node)


def equation_parts(p: etree._Element) -> Optional[EquationParts]:
    """The structure of a one-line equation paragraph, or None when it is anything else.

    Exactly one formula node; plain runs of blanks and tabs; after the formula at most a number
    that reads like (2-1), （2-1）, (3), (A-1) or (2.1); bookmarks and comment ranges anywhere.
    A field, a footnote mark, a second formula or text before the formula: None.
    """
    formulas = formula_children(p)
    if len(formulas) != 1:
        return None
    parts = EquationParts(formulas[0])
    seen_formula = False
    for child in p:
        tag = etree.QName(child).localname
        if child.tag == W + "pPr":
            continue
        if child is parts.formula:
            seen_formula = True
        elif tag in _ANCHORS:
            parts.anchors.append(child)
        elif _plain_text_run(child):
            text = "".join(t.text or "" for t in child.iter(W + "t"))
            if not norm(text):
                parts.blanks.append(child)
            elif seen_formula:
                parts.number_runs.append(child)
            else:
                return None
        else:
            return None
    parts.number = norm("".join(t.text or "" for r in parts.number_runs for t in r.iter(W + "t")))
    if parts.number and not pat.EQUATION_NUMBER_RE.match(parts.number):
        return None
    return parts


def number_text(number: str) -> tuple[Optional[str], Optional[str]]:
    """``(the number as it should be written, a warning)`` for the typed ``number`` such as ``(2-1)``.

    A half-width ``(2-1)`` becomes ``（2-1）`` (spec 3.3 item 19). A number written with a dot, ``(2.1)``,
    is left as it is: the text of the thesis refers to it ("式(2.1)") and would not change with it.
    """
    match = pat.EQUATION_NUMBER_RE.match(number)
    inner = match.group(1)
    if re.search(r"\d\s*[.]\s*\d", inner):
        return None, f"公式编号 {number} 用的是点号，和学校要求的（2-1）不同，没有改（正文里「式{number}」不会跟着变），请统一"
    return f"（{inner}）", None


def has_formula(element: etree._Element) -> bool:
    """Does a paragraph (or a table) hold a formula? An ``equation`` role needs one."""
    paragraphs = [element] if element.tag == W + "p" else list(element.iter(W + "p"))
    return any(formula_children(p) for p in paragraphs)


def layout_equation(p: etree._Element, profile: Profile, styles: StyleMap) -> list[str]:
    """One-line formula with its number: ``<tab> formula <tab> number`` in the equation style (centre tab, right tab).

    Only when the structure is confirmed (:func:`equation_parts`): then the blanks go, one tab is put
    before the formula and one between formula and number, and a half-width number gets full-width
    brackets. Anything else keeps its paragraph as it is, gets the style, and a warning.
    Returns the warnings (empty when nothing needs a second look).
    """
    clean_paragraph(p, style_id("equation"), styles)
    parts = equation_parts(p)
    if parts is None:
        return ["公式段落的结构不是「一个公式、空白或制表符、一个编号」（有域、第二个公式或其他内容），"
                "只套了公式样式，编号和位置没有动，请在 WPS 里核对"]
    warnings: list[str] = []
    if parts.formula.tag == M + "oMathPara":
        if parts.number_runs:
            warnings.append("显示公式（oMathPara）的段落里还有编号文字，没有动，请在 WPS 里核对")
        return warnings
    for blank in parts.blanks:
        p.remove(blank)
    parts.formula.addprevious(tab_run())
    if parts.number_runs:
        text, warning = number_text(parts.number)
        warnings += [warning] if warning else []
        tab = tab_run()
        parts.formula.addnext(tab)
        if text:
            for run in parts.number_runs:
                p.remove(run)
            tab.addnext(text_run(text))
        else:
            after = tab
            for run in parts.number_runs:
                after.addnext(run)
                after = run
    return warnings


def omml_width_mm(p: etree._Element, profile: Profile) -> Optional[float]:
    """Rough width of the formula of a paragraph: one symbol is ``equation.est_char_width`` wide.

    None when the width cannot be estimated (an equation object such as MathType has no text to count).
    """
    formulas = formula_children(p)
    if not formulas or not all(f.tag in (M + "oMath", M + "oMathPara") for f in formulas):
        return None
    symbols = sum(len("".join(t.itertext())) for f in formulas for t in f.iter(M + "t"))
    return symbols * profile.equation.est_char_width.mm()


def wide_equation_table(p: etree._Element, profile: Profile, styles: StyleMap) -> Optional[tuple[etree._Element, list[str]]]:
    """A formula too wide for the tab layout, in the borderless three-column table (empty | formula | number).

    Returns ``(the table that replaces the paragraph, warnings)`` (a number written with a dot is kept and reported), or None when the paragraph is not a plain
    "formula + number" paragraph with an ``m:oMath`` (nothing is changed then). The formula and any
    bookmark or comment range go to the middle cell; the number is written like :func:`layout_equation` does.
    """
    parts = equation_parts(p)
    if parts is None or parts.formula.tag != M + "oMath" or p.find(W + "pPr") is None:
        return None
    text, warning = number_text(parts.number) if parts.number else (None, None)
    number_nodes = [text_run(text)] if text else [copy.deepcopy(r) for r in parts.number_runs]
    middle = [c for c in p if c.tag != W + "pPr" and c not in parts.blanks and c not in parts.number_runs]
    widths = [w.twips() for w in profile.equation.table_widths]
    table = _no_border_table(widths)
    row = el("tr", el("trPr", el("cantSplit")), _cell(widths[0], "equation_cell", []),
             _cell(widths[1], "equation_cell", middle), _cell(widths[2], "equation_number", number_nodes))
    table.append(row)
    return table, [warning] if warning else []


def restyle_equation_table(tbl: etree._Element, profile: Profile, styles: StyleMap) -> list[str]:
    """A formula laid out in a table (formula cell, number cell): no borders, equation cell styles, full-width number.

    The structure is checked first: one row of two or three cells, exactly one formula, the number in
    the last cell as plain text. Otherwise the table is left alone and the warning says so.
    """
    rows = tbl.findall(W + "tr")
    cells = [c for row in rows for c in row.findall(W + "tc")]
    paragraphs = [[p for p in c.findall(W + "p")] for c in cells]
    holding = [i for i, ps in enumerate(paragraphs) if any(formula_children(p) for p in ps)]
    formulas = sum(len(formula_children(p)) for ps in paragraphs for p in ps)  # nodes, not paragraphs: two in one paragraph are two
    number_cell = cells[-1] if cells else None
    number_paragraphs = paragraphs[-1] if cells else []
    number = norm("".join(para_text(p) for p in number_paragraphs))
    valid = (len(rows) == 1 and 2 <= len(cells) <= 3 and formulas == 1 and len(holding) == 1 and holding[0] != len(cells) - 1
             and all(len(ps) == 1 for ps in paragraphs) and (not number or pat.EQUATION_NUMBER_RE.match(number))
             and all(_plain_text_run(c) or etree.QName(c).localname in _ANCHORS or c.tag == W + "pPr"
                     for c in number_paragraphs[0]))
    if not valid:
        return ["公式所在的表格结构不是「一行：（空格）、公式、编号」，没有改动，请在 WPS 里核对"]
    warnings: list[str] = []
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
        is_number = cell is number_cell
        for p in cell.findall(W + "p"):
            clean_paragraph(p, style_id("equation_number" if is_number else "equation_cell"), styles)
            if is_number and number:
                text, warning = number_text(number)
                warnings += [warning] if warning else []
                if text:
                    replace_text(p, text)
    return warnings


# ----- pictures ------------------------------------------------------------------------------------

def wide_pictures(p: etree._Element, profile: Profile) -> list[float]:
    """Widths (mm) of the *inline* pictures that are wider than the text block (floating ones are reported elsewhere)."""
    limit = profile.page.text_width.mm()
    widths = [int(e.get("cx", "0")) / 36000 for inline in p.iter(WP + "inline") if not in_textbox(inline) and not _in_text_box_drawing(inline)
              for e in inline.findall(WP + "extent")]
    return [w for w in widths if w > limit + 0.5]


def _in_text_box_drawing(node: etree._Element) -> bool:
    """Is ``node`` part of a drawing that is a text box (the box itself is no picture)?"""
    return any(a.tag == W + "drawing" and is_text_box(a) for a in node.iterancestors())


def floating_pictures(p: etree._Element) -> int:
    return sum(1 for anchor in p.iter(WP + "anchor") if not in_textbox(anchor) and not _in_text_box_drawing(anchor)
               and next(anchor.iter(W + "txbxContent"), None) is None)


# ----- tables --------------------------------------------------------------------------------------

_TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
                "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook"]
_TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
               "textDirection", "tcFitText", "vAlign", "hideMark"]
_TRPR_ORDER = ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight", "tblHeader",
               "tblCellSpacing", "jc", "hidden"]


def _sorted_children(parent: etree._Element, order: list[str]) -> None:
    rank = {name: n for n, name in enumerate(order)}
    children = sorted(parent, key=lambda c: rank.get(etree.QName(c).localname, len(order)))
    for child in children:
        parent.append(child)


def marked_header_rows(tbl: etree._Element) -> int:
    rows = tbl.findall(W + "tr")
    count = 0
    while count < len(rows) and rows[count].find(f"{W}trPr/{W}tblHeader") is not None:
        count += 1
    return count


def header_row_count(tbl: etree._Element) -> int:
    """How many leading rows are the header.

    The rows the author marked as header; at least one. Then a row is added when the last header row
    groups columns (a cell that spans columns *and* the next row has more cells than this one: the
    sub-headings) or when a vertical merge that starts in the header continues into the next row.
    At least one body row is left.
    """
    rows = tbl.findall(W + "tr")
    count = max(marked_header_rows(tbl), 1)
    while count < len(rows):
        last_cells = rows[count - 1].findall(W + "tc")
        spans = any(c.find(f"{W}tcPr/{W}gridSpan") is not None for c in last_cells)
        more_below = len(rows[count].findall(W + "tc")) > len(last_cells)
        continued = any(
            c.find(f"{W}tcPr/{W}vMerge") is not None and c.find(f"{W}tcPr/{W}vMerge").get(W + "val") != "restart"
            for c in rows[count].findall(W + "tc")
        )
        if not ((spans and more_below) or continued):
            break
        count += 1
    return min(count, max(len(rows) - 1, 1))


def restyle_table(tbl: etree._Element, profile: Profile, styles: StyleMap) -> int:
    """Three-line borders, centred table, one cell style (cell text size comes from the style).

    Only what the spec lists changes (6.1): the borders (table and every cell), the alignment, the cell
    paragraph style; plus the table style reference (the style sheet is replaced) and ``tblHeader`` on
    the header rows (7). Floating position, indent, shading, widths, merges and content stay.
    Returns the number of header rows that were used.
    """
    rows = tbl.findall(W + "tr")
    header_rows = header_row_count(tbl)
    lines = _boundaries(profile, len(rows), header_rows)
    old = tbl.find(W + "tblPr")
    kept = [copy.deepcopy(c) for c in old if etree.QName(c).localname not in ("tblStyle", "tblBorders", "jc")] \
        if old is not None else []
    new = el("tblPr", *kept)
    if new.find(W + "tblpPr") is None:  # a floating table is positioned by its own properties
        new.append(el("jc", val="center"))
    new.append(el("tblBorders", _edge("top", lines[0]), _edge("left", None), _edge("bottom", lines[-1]),
                  _edge("right", None), _edge("insideH", None), _edge("insideV", None)))
    _sorted_children(new, _TBLPR_ORDER)
    if old is not None:
        tbl.remove(old)
    tbl.insert(0, new)
    for r, row in enumerate(rows):
        if r < header_rows and row.find(f"{W}trPr/{W}tblHeader") is None:
            trpr = row.find(W + "trPr")
            if trpr is None:
                trpr = el("trPr")
                anchor = row.find(W + "tblPrEx")
                if anchor is not None:
                    anchor.addnext(trpr)
                else:
                    row.insert(0, trpr)
            trpr.append(el("tblHeader"))
            _sorted_children(trpr, _TRPR_ORDER)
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
        if not in_textbox(p):
            clean_paragraph(p, style_id("table_text"), styles, keep_numbering=True)
    return header_rows
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_blocks.py -q`
Expected: `37 passed`。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/build/docx_blocks.py \
  tests/word_draft/test_blocks.py
git commit -m "feat(build): format headings, references, equations and tables of a draft in place" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 8: build：从 Word 初稿生成排版副本，加端到端测试、变体样本和文字对账

`build_from_docx(structure_path, profile, output, lists=None, partial=False)` 把前面的零件串起来，步骤就是上面「在副本上做的修改」的 1～9。几个值得先看一遍的地方：

- **每个正文子节点都有去处**（`_collect_items`）：块是 `Item`；块之间的书签、批注范围标记放进后面第一个保留的块的 `markers`，输出时先于它写入；被丢弃的块的标记转给下一个保留的块；文末的标记留在文末。正文最外层的未知容器在 `preflight` 里就拒绝了。
- 正文拆开以后，每个块的元素（`Item.element`）是**原来那个 lxml 元素**，格式化是在它身上做的，然后用 `append_to_body` 放回新的位置。所以里面的 `r:embed`、`r:id`、`w:footnoteReference`、`w:commentReference` 都不会变，关系表也不用动。
- **每个保留的块必须恰好输出一次**：`_Builder.put` 记次数，所有部分写完后核对；不是 1 就报内部错误、不生成文件（只有「没选 symbols 而整组省略」的块例外，它们有警告）。
- 摘要、ABSTRACT 按**区间**取（`_split_front`）；符号表组（`_starts_symbols`：一级标题之后、下一个标题之前有 `symbol_table`）包括表前、表后的说明段和第二张表，`blocks` 认 `symbol_table` 角色。
- **每个部分的存在性检查**（`missing_parts`）：摘要、ABSTRACT、正文章节、结论、参考文献、致谢。默认缺任何一个都报错（一条错误列出全部），`--partial` 时逐项一条 `[part]` 警告，没有的部分不写。
- 分节、页眉、页脚、目录、声明页、设置都是 P2 的 `layout/` 函数：`close_section`、`add_toc`、`add_list`、`add_declaration`、`apply_settings`。`_plan_parts` 和 P2 的 `from_markdown._plan_parts` 做同一件事（按配置的 `front_order`、`back_order` 排各部分、给每部分算页眉右侧的文字），只是内容来自初稿的块。
- 旧页眉页脚的关系要在 `close_section` 之前删（`drop_old_parts`），所有 `sectPr`（包括正文末尾的）里的 `headerReference`、`footerReference` 先清掉（`_drop_section_references`），否则 python-docx 给新页眉页脚起名时会和旧部件重名。
- 两张表挨在一起 Word 会合并，`put` 在两个 `w:tbl` 之间插入 P2 的 1 磅间隔段落（公式表格后面接表格时用得到）。
- 结果是 `DocxBuildResult`（P2 `BuildResult` 加一个 `written`）；`problems` 里是 P2 的 `selfcheck`（样式、节数、页码格式、页眉文字、PAGE 域、目录域、`updateFields`）加上 `verify_package`。输出文件先写到同目录的临时文件，两项检查通过后才用 `os.replace` 换上；不通过时 `written` 是 `False`，原来的输出文件字节不变，也不留临时文件。

`docx_audit.py` 是 build 之后的**文字对账**（输出里写明它只覆盖段落文字和单元格文字，图片、公式、对象、书签、批注范围、超链接、脚注由包检查和人工核对负责）：按 build 写出的顺序（摘要、ABSTRACT、符号表、各章、再按配置的顺序放参考文献、附录、致谢）列出初稿里应该原样留下的段落和表格单元格，和副本里对应样式的段落、`TableText` 表格逐个比较；段落互换、少一段、多一段、单元格变了、表格数不同都会报出来，**有差异退出码为 1**。命令是 `python -m thesis_format.build.docx_audit structure.json 副本.docx [--lists …]`。标题、参考文献条目、公式和生成的页面不比较，build 有意改它们。

**测试**分三个文件。`test_build_docx.py` 用会话级的 `built_draft`（合规样本，带图清单和表清单）验证结果：

- 自检和包检查为空，12 节；原文件的 sha256 没变；连续 build 两次字节相同；
- 标题重新编号、顺序按配置；Word 自动编号的标题去掉 `numPr`、列表项保留；
- **正文、表格、图表题的文字逐段一致，不丢字不多字**（这里是 `test_audit.py` 里的对账，另有逐项断言）；
- 加粗、斜体、下划线、上标、下标完好；引用标注在正文、表格、图题、脚注里都是上标（包括被拆成三个 run 的 `[2,3]`），参考文献标签不是；
- **关系逐处比对**：从初稿里保留的块出发，和输出正文逐处比较每一次使用关系的地方（标签、属性、id、类型）、图片和 OLE 对象指向的字节的 sha256、超链接地址；OMML 公式逐个比较子树；少一处共用的图片引用就会被发现。脚注 id、批注 id 和锚点、批注内容都在；python-docx 不认识的部件（customXml、OLE、vmlDrawing）字节不变，消失的只有旧页眉页脚和 `stylesWithEffects`；
- 公式节点数不变、编号全角且没有重新编号；超宽的 OMML 公式变成三列表格，其余两个保持制表位版式；三线表的边框、合并、`tblHeader`；
- 旧封面、旧目录、旧页眉页脚、旧声明页的文字在整个包里找不到，目录条目指向的书签留在标题里；
- 段落上只剩样式引用，run 上只剩允许的属性，文档里没有 `rFonts`、`color`、`sz`；样式表没有主题字体；
- 再处理一遍输出得到同样的标题，且不需要人工确认；
- 结构文件的四种坏法（块数不对、段落给了表格角色、表格给了段落角色、类型不符）**各自从原始数据构造**，各断言自己的报错；
- 变体：块之间的书签标记、只含书签的段落、`w:altChunk`、符号表加说明段加第二张表、说明段在表前的符号表（以及不选 symbols 时整组省略）、标题字以数字开头的标题和句子、缺参考文献的草稿（默认报错，`--partial` 给警告）、摘要里的图和图题、附录标题的两种写法（超链接、书签留在标题里）、标题里的引用、缺父级的三级标题、没有公式的 `equation` 块；
- 每个保留的块恰好输出一次（注入一个丢块的故障，build 要停下来）；
- 注入自检失败（`selfcheck`、`verify_package` 各一次），已有的输出文件字节不变、没有临时文件、新输出不会被创建；
- 标题的 `_Toc` 书签在输出里仍然包住完整的新标题（编号在内）；
- 有 XSD 时每个 `word/*.xml` 通过 schema 校验，几个变体也是。

`test_problem_drafts.py` 逐个验证问题样本：`diagnostics(result)` 是**完整的**警告列表（类别、位置、消息、次数、顺序），每个测试都和写死的完整列表比较，所以多一条、少一条、重复一条、挪了位置都会失败。`test_audit.py` 验证对账本身：改一个字、少一段、两段互换、改一个单元格、少一张表都要报出来，命令的退出码对。

**Files:**
- Create: `src/thesis_format/build/from_docx.py`
- Create: `src/thesis_format/build/docx_audit.py`
- Create: `tests/word_draft/test_build_docx.py`
- Create: `tests/word_draft/test_problem_drafts.py`
- Create: `tests/word_draft/test_audit.py`
- Test: `tests/word_draft/test_build_docx.py`
- Test: `tests/word_draft/test_problem_drafts.py`
- Test: `tests/word_draft/test_audit.py`

- [ ] **Step 1: 写失败的测试**

```python path=tests/word_draft/test_build_docx.py
"""End to end: the compliant draft through analyze and build, and the problem drafts."""
import hashlib
import json
import posixpath
import re
import zipfile
from pathlib import Path

import pytest
from docx import Document
from lxml import etree

from thesis_format.analyze.docx_reader import W, body_blocks, para_text
from thesis_format.build.docx_package import verify_package
from thesis_format.analyze.docx_preflight import UnsupportedDocxError
from thesis_format.build.from_docx import build_from_docx
from thesis_format.errors import BuildError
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


def uses(path: Path, elements, relationships) -> list[tuple]:
    """Every use of a relationship inside ``elements``, in order: (tag, attribute, id, type, target, digest of the target).

    A picture or an embedded object is identified by the sha256 of the bytes it points at, a link by its address, so a use
    that points at the wrong part, or at a copy with other bytes, differs.
    """
    out = []
    with zipfile.ZipFile(path) as z:
        for element in elements:
            for node in element.iter():
                if node.tag in (W + "headerReference", W + "footerReference"):
                    continue  # the new sections have their own
                for key, value in node.attrib.items():
                    if key.startswith("{" + R_NS + "}") or key.endswith("}relid"):
                        kind, target, external = relationships[value]
                        digest = target if external else hashlib.sha256(z.read(posixpath.normpath(posixpath.join("word", target)))).hexdigest()
                        out.append((etree.QName(node).localname, etree.QName(key).localname, value, kind.rsplit("/", 1)[-1], digest))
    return out


def omath_trees(elements) -> list[bytes]:
    return [etree.tostring(m, method="c14n") for element in elements for m in element.iter(M + "oMath")]


def test_every_relationship_use_of_the_kept_blocks_is_the_same_before_and_after(built_draft):
    """Walk the blocks that are kept in the draft and the body of the output and compare use by use: the same
    ids, types and targets, the same bytes behind each picture and object, the same link address, the same formulas."""
    from thesis_format.analyze.docx_reader import body_blocks

    source_blocks = body_blocks(Document(str(built_draft.source)))
    kept = [source_blocks[b.index - 1] for b in built_draft.analysis.structure.blocks if b.role != "discard"]
    kept = [b for b in kept if b.tag != W + "sdt"]
    body = xml_of(built_draft.output, "word/document.xml").find(W + "body")
    before = uses(built_draft.source, kept, rels_of(built_draft.source))
    after = uses(built_draft.output, [c for c in body if c.tag in (W + "p", W + "tbl")], rels_of(built_draft.output))
    assert before == after and len(before) == 4  # the link, the picture, the OLE object and its preview (the same picture)
    assert {u[3] for u in before} == {"image", "hyperlink", "oleObject"}
    assert [u[2] for u in before].count([u[2] for u in before if u[3] == "image"][0]) == 2  # the shared picture is used twice
    assert omath_trees(kept) == omath_trees(body.iterchildren(W + "p", W + "tbl")) and len(omath_trees(kept)) == 3


def test_a_use_that_is_changed_or_dropped_is_seen_by_the_comparison(built_draft, tmp_path):
    """The comparison would notice if one of the two uses of the shared picture went away."""
    body = xml_of(built_draft.output, "word/document.xml").find(W + "body")
    first = next(iter(body.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip")))
    first.getparent().remove(first)
    rels = rels_of(built_draft.output)
    assert len(uses(built_draft.output, [body], rels)) == 3


def test_footnotes_comments_and_embedded_parts_are_kept_with_their_ids_and_bytes(built_draft):
    out_rels = rels_of(built_draft.output)
    assert any(v[0].endswith("/footnotes") for v in out_rels.values()) and any(v[0].endswith("/comments") for v in out_rels.values())
    document = xml_of(built_draft.output, "word/document.xml")
    assert document.find(f".//{W}footnoteReference").get(W + "id") == "1"
    assert [f.get(W + "id") for f in xml_of(built_draft.output, "word/footnotes.xml").findall(W + "footnote")] == ["-1", "0", "1"]
    comment_ids = {c.get(W + "id") for c in xml_of(built_draft.output, "word/comments.xml").findall(W + "comment")}
    assert comment_ids == {"0"}
    for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
        assert document.find(f".//{W}{tag}").get(W + "id") == "0"
    assert "请补充依据" in "".join(xml_of(built_draft.output, "word/comments.xml").itertext())
    with zipfile.ZipFile(built_draft.source) as before, zipfile.ZipFile(built_draft.output) as after:
        for name in ("word/embeddings/oleObject1.bin", "word/media/image1.png", "customXml/item1.xml", "word/drawings/vmlDrawing1.vml"):
            assert before.read(name) == after.read(name), name  # byte for byte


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
    for gone in ("论文题目", "旧封面页眉", "旧正文页眉", "旧封面页脚", "旧正文页脚", "PAGEREF", "w:anchor=", "旧稿里的声明正文第一段"):
        assert gone not in everything, gone
    # the bookmarks the old contents entries pointed at sit in the headings and stay (nothing links to them any more)
    assert everything.count('w:name="_Toc1"') == 1 and everything.count('w:name="_Toc2"') == 1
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


def test_every_wordprocessingml_part_of_the_output_is_schema_valid(built_draft, wml_schema):
    schema = wml_schema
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


def edited_structure(run, edit) -> None:
    """Rewrite structure.json from the data analyze wrote (each test starts from the original data)."""
    data = json.loads(run.structure.read_text(encoding="utf-8"))
    edit(data)
    run.structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")


def test_a_structure_with_the_wrong_number_of_blocks_is_refused(run_draft, tmp_path):
    run = run_draft()
    edited_structure(run, lambda data: data["blocks"].pop())
    with pytest.raises(StructureError, match="structure.json 有 55 个块，初稿现在有 56 个，对不上"):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "again.docx")


def test_a_paragraph_given_a_table_role_and_a_table_given_a_paragraph_role_are_refused(run_draft, tmp_path):
    def paragraph_as_table(data):
        next(b for b in data["blocks"] if b["role"] == "body")["role"] = "table"

    run = run_draft()
    edited_structure(run, paragraph_as_table)
    with pytest.raises(StructureError, match="是段落，不能是 table"):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "again.docx")
    run = run_draft()
    edited_structure(run, lambda data: next(b for b in data["blocks"] if b["kind"] == "table").update(role="body"))
    with pytest.raises(StructureError, match="是表格，不能是 body"):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "again.docx")


def test_a_block_whose_kind_does_not_match_the_draft_is_refused(run_draft, tmp_path):
    run = run_draft()
    edited_structure(run, lambda data: data["blocks"][6].update(kind="table", role="table"))
    with pytest.raises(StructureError, match="第 7 个块和初稿对不上"):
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


# ----- nothing is lost, nothing is emitted twice ---------------------------------------------------

def body_names(path: Path) -> list[str]:
    return [b.get(W + "name") for b in xml_of(path, "word/document.xml").iter(W + "bookmarkStart")]


def test_markers_between_blocks_are_carried_to_the_next_kept_block(run_draft):
    run = run_draft("body_markers")
    assert run.result.problems == [] and "loose" in body_names(run.output)
    body = xml_of(run.output, "word/document.xml").find(W + "body")
    start = next(i for i, c in enumerate(body) if c.tag == W + "bookmarkStart" and c.get(W + "name") == "loose")
    assert para_text(body[start + 1]) == "现有方法大致分为两类。" and body[start + 2].tag == W + "bookmarkEnd"


def test_a_paragraph_that_only_holds_an_anchor_is_kept_after_it_is_confirmed(run_draft):
    run = run_draft("anchor_paragraph", edits={"实验设置": "heading_3", "": "body"})
    assert [b.confidence for b in run.analysis.structure.blocks if b.text == "" and b.role == "body"] == [0.7]
    assert "anchor_only" in body_names(run.output) and run.result.problems == []


def test_a_body_child_that_is_no_block_stops_analyze_before_anything_is_written(make_draft, tmp_path):
    from thesis_format.analyze.docx_analyzer import analyze_docx

    with pytest.raises(UnsupportedDocxError, match="正文的第 \\d+ 个子节点是 altChunk"):
        analyze_docx(make_draft("alt_chunk"), tmp_path / "s.json")
    assert not (tmp_path / "s.json").exists()


def test_a_symbol_list_with_a_note_and_a_second_table_keeps_every_block_once(run_draft):
    run = run_draft("symbols_with_note")
    assert run.analysis.structure.options.lists == ["symbols"] and run.result.problems == []
    roles = [(b.role, b.text) for b in run.analysis.structure.blocks if b.index in range(17, 23)]
    assert [r for r, _ in roles if r in ("symbol_table", "table")] == ["symbol_table", "table"]
    paragraphs = [para_text(p) for p in output_paragraphs(run.output)]
    assert paragraphs.count("表中单位均为国际单位。") == 1 and paragraphs.count("主要符号说明") == 1
    cells = [para_text(p) for t in xml_of(run.output, "word/document.xml").iter(W + "tbl") for p in t.iter(W + "p")]
    assert cells[:5] == ["符号", "含义", "单位", "N", "样本数"] and "召回率" in cells and cells.count("个") == 1
    assert len(Document(str(run.output)).tables) == 3 and len(run.result.plans) == 11
    assert [w.kind for w in run.result.warnings] == ["comment", "table", "table", "equation"]  # the two-row header and the symbol reminder


def test_a_symbol_list_that_is_switched_off_is_left_out_whole_and_says_so(run_draft):
    run = run_draft("symbols_with_note", lists=["figures"])
    assert [w for w in run.result.warnings if w.kind == "lists"][0].message.startswith("初稿里有主要符号说明（第 18 个块起），但没有选择 symbols")
    paragraphs = [para_text(p) for p in output_paragraphs(run.output)]
    assert "表中单位均为国际单位。" not in paragraphs and len(Document(str(run.output)).tables) == 1


def test_a_picture_and_its_caption_inside_the_abstract_stay_between_its_text_and_its_keywords(run_draft):
    run = run_draft("figure_in_abstract")
    styles = [style_of(p) for p in output_paragraphs(run.output)][:8]
    assert styles == ["Heading1", "ThesisBody", "ThesisBody", "ThesisFigure", "FigureCaption", "ThesisKeywords", "Heading1", "ThesisBody"]
    assert run.result.problems == []


def test_a_block_that_is_not_emitted_exactly_once_stops_the_build_instead_of_losing_it(run_draft, monkeypatch):
    from thesis_format.build import from_docx

    monkeypatch.setattr(from_docx._Builder, "simple_title", lambda self, item, key: None)  # the references title would vanish
    with pytest.raises(BuildError, match="内部错误：第 \\[44, 50\\] 个块没有恰好输出一次"):
        run_draft()


def test_no_section_property_of_the_draft_keeps_a_header_or_footer_reference(make_draft):
    from thesis_format.build.from_docx import _drop_section_references

    doc = Document(str(make_draft()))
    sects = list(doc.element.body.iter(W + "sectPr"))
    assert len(sects) == 2 and all(s.find(W + "headerReference") is not None for s in sects)  # one in a paragraph, one at the end
    _drop_section_references(doc)
    assert not [n for n in doc.element.body.iter(W + "headerReference", W + "footerReference")]


# ----- headings and appendix: text changes keep the anchors -----------------------------------------

def appendix_draft(make_draft, tmp_path, replacement: str):
    from docx_samples import edit_part

    old = '<w:t xml:space="preserve">附录A 网络结构参数</w:t></w:r>'
    return edit_part(make_draft(), tmp_path / "a.docx", "word/document.xml", lambda xml: xml.replace(old, replacement, 1))


def test_an_appendix_title_in_the_heading_paragraph_keeps_its_link_and_bookmark(make_draft, run_source, tmp_path):
    path = appendix_draft(make_draft, tmp_path, '<w:t xml:space="preserve">附录A </w:t></w:r><w:bookmarkStart w:id="31" w:name="app_title"/>'
                          '<w:hyperlink w:anchor="_Toc1"><w:r><w:t>网络结构参数</w:t></w:r></w:hyperlink><w:bookmarkEnd w:id="31"/>')
    run = run_source(path)
    paragraphs = output_paragraphs(run.output)
    label = next(p for p in paragraphs if para_text(p) == "附录A")
    title = next(p for p in paragraphs if style_of(p) == "AppendixTitle")
    assert style_of(label) == "Heading1" and para_text(title) == "网络结构参数"
    assert [c.tag.split("}")[1] for c in title] == ["pPr", "bookmarkStart", "hyperlink", "bookmarkEnd"]
    assert "网络结构参数" in [plan.header_right for plan in run.result.plans] and run.result.problems == []


def test_an_appendix_written_in_two_paragraphs_gets_its_header_from_the_second(make_draft, run_source, tmp_path):
    path = appendix_draft(make_draft, tmp_path, '<w:t xml:space="preserve">附录A</w:t></w:r></w:p><w:p><w:r><w:t>网络结构参数</w:t></w:r>')
    run = run_source(path)
    roles = [b.role for b in run.analysis.structure.blocks if b.text in ("附录A", "网络结构参数")]
    assert roles == ["appendix_heading", "appendix_title"]
    assert [para_text(p) for p in output_paragraphs(run.output) if style_of(p) in ("Heading1", "AppendixTitle")][-3:] == ["附录A", "网络结构参数", "致谢"]
    assert "网络结构参数" in [plan.header_right for plan in run.result.plans] and "附录A" not in [plan.header_right for plan in run.result.plans]


def test_a_citation_in_the_title_of_an_appendix_is_refused_in_both_forms(make_draft, run_source, tmp_path):
    path = appendix_draft(make_draft, tmp_path, '<w:t xml:space="preserve">附录A 网络结构参数[1]</w:t></w:r>')
    with pytest.raises(BuildError, match="各级标题里不能有引用标注"):
        run_source(path)
    path = appendix_draft(make_draft, tmp_path, '<w:t xml:space="preserve">附录A</w:t></w:r></w:p><w:p><w:r><w:t>网络结构参数[1]</w:t></w:r>')
    with pytest.raises(BuildError, match="各级标题里不能有引用标注"):
        run_source(path)


def test_a_third_level_heading_without_a_second_level_one_is_refused(tmp_path):
    from docx_samples import append_xml, para

    from thesis_format.analyze.docx_analyzer import analyze_docx

    doc = Document()
    append_xml(doc, para("第1章 绪论", style="Heading1", messy=False) + para("1.1.1 小节", style="Heading3", messy=False))
    doc.save(str(tmp_path / "t.docx"))
    analyze_docx(tmp_path / "t.docx", tmp_path / "s.json")
    with pytest.raises(BuildError, match="第 2 个块是三级标题，但它前面没有二级标题（缺少父级标题）"):
        build_from_docx(tmp_path / "s.json", load_profile("bigc"), tmp_path / "o.docx", partial=True)


def test_a_block_with_the_equation_role_that_holds_no_formula_is_refused(run_draft):
    run = run_draft()
    edited_structure(run, lambda data: next(b for b in data["blocks"] if b["text"] == "表中数据来自自建数据集。").update(role="equation"))
    with pytest.raises(BuildError, match="角色是公式（equation），但里面没有公式"):
        build_from_docx(run.structure, load_profile("bigc"), run.output.with_name("again.docx"))


# ----- the output file is replaced only after the checks ----------------------------------------------

@pytest.mark.parametrize("hook", ["verify_package", "selfcheck"])
def test_a_failed_check_leaves_an_existing_output_byte_for_byte_and_no_temporary_file(run_draft, monkeypatch, hook):
    from thesis_format.build import from_docx

    run = run_draft()
    before = run.output.read_bytes()
    monkeypatch.setattr(from_docx, hook, lambda *args, **kwargs: ["注入的问题"])
    result = build_from_docx(run.structure, load_profile("bigc"), run.output)
    assert "注入的问题" in result.problems and result.written is False
    assert run.output.read_bytes() == before
    assert [p.name for p in run.output.parent.iterdir() if p.name.startswith(".")] == []


def test_a_failed_check_does_not_create_a_new_output_either(run_draft, monkeypatch, tmp_path):
    from thesis_format.build import from_docx

    run = run_draft()
    monkeypatch.setattr(from_docx, "verify_package", lambda path: ["注入的问题"])
    target = tmp_path / "new" / "o.docx"
    result = build_from_docx(run.structure, load_profile("bigc"), target)
    assert result.written is False and not target.exists() and list(target.parent.iterdir()) == []


def test_a_good_build_replaces_an_older_output_and_leaves_no_temporary_file(run_draft, tmp_path):
    run = run_draft()
    run.output.write_bytes(b"old")
    assert build_from_docx(run.structure, load_profile("bigc"), run.output).written is True
    assert run.output.read_bytes() != b"old" and zipfile.is_zipfile(run.output)
    assert [p.name for p in run.output.parent.iterdir() if p.name.startswith(".")] == []


# ----- a formula that is too wide for the tab layout ---------------------------------------------------

def test_a_wide_omml_formula_goes_into_the_three_column_table_and_the_tab_layout_is_kept_for_the_others(make_draft, run_source, tmp_path):
    from docx_samples import edit_part

    wide = edit_part(make_draft(), tmp_path / "wide.docx", "word/document.xml", lambda xml: xml.replace("<m:t>E=mc</m:t>", "<m:t>" + "x" * 60 + "</m:t>"))
    run = run_source(wide)
    assert run.result.problems == [] and [w.kind for w in run.result.warnings] == ["comment", "table", "equation"]
    body = xml_of(run.output, "word/document.xml").find(W + "body")
    tables = [t for t in body.iter(W + "tbl") if t.find(f".//{W}pStyle") is not None and
              t.find(f".//{W}pStyle").get(W + "val") == "ThesisEquationCell"]
    assert len(tables) == 1
    cells = tables[0].findall(f"{W}tr/{W}tc")
    assert [len(list(c.iter(M + "oMath"))) for c in cells] == [0, 1, 0] and para_text(cells[2]) == "（1-1）"
    assert len(list(body.iter(M + "oMath"))) == 3  # none lost
    equations = [para_text(p) for p in output_paragraphs(run.output) if style_of(p) == "ThesisEquation"]
    assert equations == ["\t\t（1-2）", "\t\t（1-3）"]  # the other two keep the paragraph layout


@pytest.mark.parametrize("problem", ["symbols_with_note", "figure_in_abstract", "body_markers"])
def test_the_variants_are_schema_valid_too(run_draft, wml_schema, problem):
    schema = wml_schema
    run = run_draft(problem)
    with zipfile.ZipFile(run.output) as z:
        for name in ("word/document.xml", "word/footnotes.xml", "word/styles.xml", "word/settings.xml"):
            root = etree.fromstring(z.read(name))
            for element in root.iter():
                element.attrib.pop(MC + "Ignorable", None)
            assert schema.validate(root), (name, [e.message[:200] for e in list(schema.error_log)[:3]])


def test_markers_before_a_dropped_block_travel_to_the_next_kept_block_and_the_last_ones_are_kept_at_the_end(tmp_path):
    from docx_samples import append_xml, para

    from thesis_format.analyze.docx_analyzer import analyze_docx
    from thesis_format.build.from_docx import _collect_items
    from thesis_format.structure import load_structure

    doc = Document()
    markers = lambda n: f'<w:commentRangeStart w:id="{n}"/><w:bookmarkStart w:id="{n}" w:name="m{n}"/>'  # noqa: E731
    append_xml(doc, markers(1) + para("某大学论文", messy=False) + markers(2) + para("第1章 绪论", style="Heading1", messy=False)
               + para("正文。", messy=False) + '<w:commentRangeEnd w:id="1"/><w:bookmarkEnd w:id="1"/>')
    doc.save(str(tmp_path / "t.docx"))
    analyze_docx(tmp_path / "t.docx", tmp_path / "s.json")
    structure = load_structure(tmp_path / "s.json")
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    assert [b["role"] for b in data["blocks"]] == ["discard", "heading_1", "body"]
    opened = Document(str(tmp_path / "t.docx"))
    blocks = [c for c in opened.element.body if c.tag in (W + "p", W + "tbl")]
    kept, dropped, trailing = _collect_items(structure, blocks, opened)
    names = lambda items: [(etree.QName(m).localname, m.get(W + "id")) for m in items]  # noqa: E731
    assert [i.index for i in kept] == [2, 3] and [i.index for i in dropped] == [1]
    assert names(kept[0].markers) == [("commentRangeStart", "1"), ("bookmarkStart", "1"), ("commentRangeStart", "2"), ("bookmarkStart", "2")]
    assert kept[1].markers == [] and dropped[0].markers == []
    assert names(trailing) == [("commentRangeEnd", "1"), ("bookmarkEnd", "1")]


def test_the_bookmark_of_a_heading_covers_the_whole_new_title_number_included(built_draft):
    paragraphs = {name: next(p for p in output_paragraphs(built_draft.output)
                             if any(b.get(W + "name") == name for b in p.iter(W + "bookmarkStart")))
                  for name in ("_Toc1", "_Toc2", "_Toc3")}
    expected = {"_Toc1": "第1章  绪论", "_Toc2": "1.1  研究背景", "_Toc3": "第2章  方法设计"}
    for name, p in paragraphs.items():
        kids = list(p)
        start = next(i for i, c in enumerate(kids) if c.tag == W + "bookmarkStart" and c.get(W + "name") == name)
        end = next(i for i, c in enumerate(kids) if c.tag == W + "bookmarkEnd" and c.get(W + "id") == kids[start].get(W + "id"))
        assert "".join(para_text(c) for c in kids[start + 1:end]) == expected[name], name


def test_the_dotted_number_warning_of_a_wide_formula_reaches_the_result(make_draft, run_source, tmp_path):
    from docx_samples import edit_part

    wide = edit_part(make_draft(), tmp_path / "wide.docx", "word/document.xml",
                     lambda xml: xml.replace("<m:t>E=mc</m:t>", "<m:t>" + "x" * 60 + "</m:t>").replace("(1-1)", "(1.1)"))
    run = run_source(wide)
    messages = [w.message for w in run.result.warnings if w.kind == "equation" and w.location]
    assert len(messages) == 1 and "(1.1) 用的是点号" in messages[0]
    cells = [para_text(p) for t in xml_of(run.output, "word/document.xml").iter(W + "tbl") for p in t.iter(W + "p")]
    assert "(1.1)" in cells


def test_a_note_in_front_of_the_symbol_table_belongs_to_the_symbol_list(run_draft):
    run = run_draft("symbols_note_first")
    assert run.analysis.structure.options.lists == ["symbols"] and run.result.problems == []
    body = xml_of(run.output, "word/document.xml").find(W + "body")
    flow = [(c.tag.split("}")[1], para_text(c) if c.tag == W + "p" else "") for c in body if c.tag in (W + "p", W + "tbl")]
    at = flow.index(("p", "主要符号说明"))
    assert flow[at + 1] == ("p", "下表按英文字母排列。") and flow[at + 2][0] == "tbl"  # title, note, symbol table
    assert sum(1 for kind, text in flow if text == "下表按英文字母排列。") == 1
    assert len(Document(str(run.output)).tables) == 2  # the symbol table and the table of chapter 1


def test_a_heading_with_a_digit_in_its_words_is_numbered_but_a_sentence_with_a_number_stays_body_text(run_draft):
    run = run_draft("heading_digit_title", edits={"实验设置": "heading_3", "1.5 倍提升": "body"})
    headings = [para_text(p) for p in output_paragraphs(run.output) if style_of(p) in ("Heading1", "Heading2", "Heading3")]
    assert "1.3  3D模型" in headings and "1.5 倍提升" not in headings
    assert "1.5 倍提升" in [para_text(p) for p in output_paragraphs(run.output) if style_of(p) == "ThesisBody"]
    assert run.result.problems == []
```

```python path=tests/word_draft/test_problem_drafts.py
"""Each problem draft carries one known problem and must report exactly that one, nothing else.

``diagnostics(result)`` is the *whole* list of warnings as ``(kind, location, message)``, in order; the tests
compare it with the full expected list, so a warning that appears twice, moves or is added fails.
"""
import json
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

COMMENT = ("comment", "", "初稿里有 1 条批注，批注会保留在副本里。")


def table_header(n: int) -> tuple:
    return ("table", f"第 {n} 个块", "表头按 2 行处理（根据合并单元格推断，初稿里标记的是 0 行），请在 WPS 里核对表头线的位置")


def formula_object(n: int) -> tuple:
    return ("equation", "", f"第 {n} 个块的公式是公式对象（比如 MathType），没法估计宽度，请在 WPS 里核对有没有超出版心、编号有没有被挤到下一行")


def diagnostics(result) -> list[tuple]:
    return [(w.kind, w.location, w.message) for w in result.warnings]


def paragraphs(path, style):
    root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    return [para_text(p) for p in root.iter(W + "p")
            if p.find(f"{W}pPr/{W}pStyle") is not None and p.find(f"{W}pPr/{W}pStyle").get(W + "val") == style]


def test_the_compliant_draft_reports_exactly_these_three_things(built_draft):
    assert diagnostics(built_draft.result) == [COMMENT, table_header(32), formula_object(36)]
    assert built_draft.result.problems == [] and built_draft.result.written


def test_a_citation_in_a_heading_is_an_error_that_names_the_heading_and_writes_nothing(run_draft, tmp_path):
    with pytest.raises(BuildError) as exc:
        run_draft("heading_citation")
    assert str(exc.value) == "各级标题里不能有引用标注，程序不自动改，请在初稿里改掉再重新运行：\n  第 19 个块：1.1 研究背景[1]"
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
    assert diagnostics(run.result) == [COMMENT, table_header(34), formula_object(38)]
    assert run.result.problems == []
    assert paragraphs(run.output, "FigureCaption") == ["图1-1 整体技术路线[4]", "图1-1 第二张图"]
    assert paragraphs(run.output, "TableCaption") == ["表1-1 实验统计"]


def test_a_content_control_is_refused_in_preflight_with_its_position(run_draft):
    with pytest.raises(UnsupportedDocxError) as exc:
        run_draft("unsupported_sdt")
    assert str(exc.value).startswith("第 20 个块是内容控件（w:sdt）")


def test_a_missing_abstract_is_an_error_unless_the_draft_is_partial(run_draft):
    with pytest.raises(BuildError, match="缺少摘要的正文、关键词（角色 abstract、keywords）.*--partial"):
        run_draft("no_abstract")
    run = run_draft("no_abstract", partial=True)
    assert diagnostics(run.result) == [
        COMMENT,
        ("part", "", "初稿里缺少摘要的正文、关键词（角色 abstract、keywords），已跳过"),
        ("part", "", "初稿里缺少ABSTRACT的正文、关键词（角色 abstract_en、keywords_en），已跳过"),
        table_header(25), formula_object(29)]
    assert run.result.problems == [] and len(run.result.plans) == 8 and len(Document(str(run.output)).sections) == 8


def test_a_second_level_heading_in_an_appendix_is_an_error(run_draft):
    with pytest.raises(BuildError) as exc:
        run_draft("heading_in_appendix")
    assert str(exc.value).startswith("第 50 个块是二、三级标题，但它不在某一章里。附录、致谢下面不能再分二级、三级标题")


def test_a_text_box_is_reported_and_its_text_and_format_are_left_alone(run_draft):
    run = run_draft("textbox")
    assert diagnostics(run.result) == [
        COMMENT, ("textbox", "第 20 个块", "文本框或形状里的文字没有套用格式，请在 WPS 里手动检查"), table_header(33), formula_object(37)]
    document = zipfile.ZipFile(run.output).read("word/document.xml").decode()
    assert "文本框里的字" in document and '<w:sz w:val="40"/>' in document  # direct size kept inside the box


def test_a_text_box_is_not_a_picture_and_a_citation_in_it_is_not_touched(tmp_path, make_draft, run_source):
    path = make_draft("textbox")
    from docx_samples import edit_part

    edited = edit_part(path, tmp_path / "t.docx", "word/document.xml",
                       lambda xml: xml.replace("文本框里的字", "框里的[1]"))
    run = run_source(edited)
    root = etree.fromstring(zipfile.ZipFile(run.output).read("word/document.xml"))
    boxes = [t for t in root.iter(W + "t") if "框里的[1]" in (t.text or "")]
    assert boxes and all(t.getparent().find(f"{W}rPr/{W}vertAlign") is None for t in boxes)  # no superscript inside the box
    assert [b.role for b in run.analysis.structure.blocks if b.index == 20] == ["body"]  # not a figure


def test_a_picture_wider_than_the_text_block_is_reported_and_not_resized(run_draft):
    run = run_draft("wide_picture")
    assert diagnostics(run.result) == [
        COMMENT, ("picture", "第 31 个块", "图片宽 200 mm，超过版心 150 mm，没有改动，请在 WPS 里缩小"), table_header(34), formula_object(38)]
    assert f'cx="{200 * 36000}"' in zipfile.ZipFile(run.output).read("word/document.xml").decode()


def test_a_gap_in_the_reference_numbers_is_reported_and_the_numbers_are_kept(run_draft):
    run = run_draft("reference_gap")
    assert diagnostics(run.result) == [
        COMMENT, table_header(32),
        ("reference", "第 47 个块", "参考文献编号是 [4]，按顺序应为 [3]。编号保留初稿的写法，请核对正文引用"), formula_object(36)]
    assert [t[:3] for t in paragraphs(run.output, "ThesisReference1")] == ["[1]", "[2]", "[4]"]


def test_a_chapter_number_that_differs_from_the_order_is_renumbered_with_a_warning(run_draft):
    run = run_draft("chapter_number_mismatch")
    assert diagnostics(run.result) == [
        COMMENT, table_header(32),
        ("heading", "第 37 个块", "初稿写的编号是「第三章」，按顺序重新编号成「第2章」。图、表、公式的编号和正文里的引用不会跟着改，请核对是否对得上"),
        formula_object(36)]
    assert "第2章  方法设计" in paragraphs(run.output, "Heading1")


def test_a_comment_on_a_discarded_block_is_reported(make_draft, run_source):
    path = make_draft()
    doc = Document(str(path))
    doc.add_comment(doc.paragraphs[0].runs, text="封面上的批注", author="导师", initials="DS")  # a comment on the cover
    doc.save(str(path))
    result = run_source(path).result
    assert diagnostics(result) == [
        ("comment", "", "初稿里有 2 条批注，批注会保留在副本里。"),
        ("discard", "第 1 个块", "被丢弃的内容里有批注，它们失去了在正文里的位置"), table_header(32), formula_object(36)]
    assert result.problems == []


def test_partial_keeps_an_abstract_whose_keywords_were_thrown_away(make_draft, tmp_path):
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
    assert diagnostics(result) == [
        COMMENT, ("part", "", "初稿里缺少摘要的关键词（角色 keywords）"), table_header(32), formula_object(36)]
    assert any("本文提出一种" in t for t in [para_text(p) for p in Document(str(tmp_path / "o.docx")).element.body.iter(W + "p")])


def test_a_draft_without_references_is_an_error_by_default_and_a_warning_with_partial(run_draft):
    with pytest.raises(BuildError) as exc:
        run_draft("no_references")
    assert str(exc.value).startswith("初稿里缺少参考文献（角色 references_heading）。只处理部分章节的草稿，请加 --partial")
    run = run_draft("no_references", partial=True)
    assert diagnostics(run.result) == [
        COMMENT, ("part", "", "初稿里缺少参考文献（角色 references_heading），已跳过"), table_header(32), formula_object(36)]
    assert run.result.problems == [] and len(run.result.plans) == 9  # the references section is not written
    assert "参考文献" not in [para_text(p) for p in Document(str(run.output)).element.body.iter(W + "p")]


def test_every_part_of_a_thesis_has_an_existence_check(tmp_path):
    """Each missing part is named; the default mode lists all of them in one error, partial gives one warning each."""
    from docx_samples import append_xml, para

    from thesis_format.analyze.docx_analyzer import analyze_docx

    doc = Document()
    append_xml(doc, para("正文，没有标题。", messy=False))
    doc.save(str(tmp_path / "t.docx"))
    analysis = analyze_docx(tmp_path / "t.docx", tmp_path / "s.json")
    assert [n for n in analysis.notices if n.startswith("没有识别到")] == [
        f"没有识别到{x}。" for x in ("摘要", "关键词", "ABSTRACT", "KEYWORDS", "正文章节", "结论", "参考文献", "致谢")]
    # nothing in the draft is a heading, so the body is "in front of any heading": the draft cannot be built at all
    with pytest.raises(BuildError, match="前面没有标题"):
        build_from_docx(tmp_path / "s.json", load_profile("bigc"), tmp_path / "o.docx", partial=True)
```

```python path=tests/word_draft/test_audit.py
from docx_samples import edit_part

from thesis_format.build.docx_audit import audit, expected_in_output_order, main
from thesis_format.profile import load_profile

PROFILE = load_profile("bigc")


def test_the_built_draft_passes_and_the_expected_text_is_in_output_order(built_draft):
    assert audit(built_draft.structure, built_draft.output, PROFILE) == []
    texts, tables = expected_in_output_order(built_draft.structure, PROFILE)
    assert texts[:3] == ["针对工业表面缺陷检测问题，本文提出一种注意力机制改进的检测网络，面积为 m2。", "实验表明，该方法的检测精度提升明显。",
                         "关键词：深度学习；缺陷检测；注意力机制"]
    assert len(texts) == 20 and tables == [["类别", "样本数", "", "训练", "测试", "划痕", "1200[5]", "300", "污点", "900", "225"]]


def swap(old_a, old_b):
    """Swap two paragraph texts in the output (what a build that moved a paragraph would do)."""
    def edit(xml):
        return xml.replace(old_a, "@@").replace(old_b, old_a).replace("@@", old_b)

    return edit


def test_a_changed_a_missing_and_a_swapped_paragraph_and_a_changed_cell_are_all_reported(built_draft, tmp_path):
    text = "实验在单张显卡上完成。"
    changed = edit_part(built_draft.output, tmp_path / "c.docx", "word/document.xml", lambda x: x.replace(text, text + "多"))
    assert any("实验在单张显卡上完成。多" in p for p in audit(built_draft.structure, changed, PROFILE))
    missing = edit_part(built_draft.output, tmp_path / "m.docx", "word/document.xml", lambda x: x.replace(text, ""))
    assert len(audit(built_draft.structure, missing, PROFILE)) >= 1
    swapped = edit_part(built_draft.output, tmp_path / "s.docx", "word/document.xml",
                        swap("网络由骨干、颈部和检测头三部分组成。", "实验在单张显卡上完成。"))
    assert audit(built_draft.structure, swapped, PROFILE)  # same paragraphs, other order: a Counter would miss this
    cell = edit_part(built_draft.output, tmp_path / "t.docx", "word/document.xml", lambda x: x.replace("1200", "1201"))
    assert any("第 1 张表格的单元格文字不一致" in p for p in audit(built_draft.structure, cell, PROFILE))


def test_a_missing_table_is_reported(built_draft, tmp_path):
    def drop_table(xml):
        a, b = xml.index("<w:tbl>"), xml.index("</w:tbl>") + len("</w:tbl>")
        return xml[:a] + xml[b:]

    gone = edit_part(built_draft.output, tmp_path / "g.docx", "word/document.xml", drop_table)
    assert "表格数不一致：初稿 1 张，副本 0 张" in audit(built_draft.structure, gone, PROFILE)


def test_the_command_exits_with_one_on_a_difference_and_zero_when_the_text_is_the_same(built_draft, tmp_path, capsys):
    args = [str(built_draft.structure), str(built_draft.output), "--lists", "figures,tables"]
    assert main(args) == 0
    out = capsys.readouterr().out
    assert "文字对账：20 段、1 张表格，一致" in out
    assert "覆盖：段落文字" in out and "不覆盖：图片、公式、嵌入对象、书签、批注范围、超链接、脚注" in out and "包检查" in out
    bad = edit_part(built_draft.output, tmp_path / "b.docx", "word/document.xml", lambda x: x.replace("实验在单张显卡上完成。", "别的"))
    assert main([str(built_draft.structure), str(bad)]) == 1
    assert "有 " in capsys.readouterr().out


def test_the_symbol_list_is_expected_only_when_it_is_built(run_draft):
    run = run_draft("symbols_with_note")
    assert audit(run.structure, run.output, PROFILE) == []
    texts, tables = expected_in_output_order(run.structure, PROFILE)
    assert "表中单位均为国际单位。" in texts and len(tables) == 3
    off = run_draft("symbols_with_note", lists=["figures"])
    assert audit(off.structure, off.output, PROFILE, ["figures"]) == []
    assert "表中单位均为国际单位。" not in expected_in_output_order(off.structure, PROFILE, ["figures"])[0]


def test_a_note_before_the_symbol_table_is_audited_in_its_place(run_draft):
    run = run_draft("symbols_note_first")
    assert audit(run.structure, run.output, PROFILE) == []
    assert "下表按英文字母排列。" in expected_in_output_order(run.structure, PROFILE)[0]
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/word_draft/test_build_docx.py tests/word_draft/test_problem_drafts.py tests/word_draft/test_audit.py -q`
Expected: FAIL：收集阶段 `ModuleNotFoundError: No module named 'thesis_format.build.from_docx'`（三个文件各一个错误）。

- [ ] **Step 3: 写实现**

```python path=src/thesis_format/build/from_docx.py
"""Build a thesis .docx from a Word draft and its structure.json (spec 6.1, 7).

The draft is read into memory and changed there; the original file is never written. The body is
taken apart, the blocks are formatted in place (the very same XML elements, so every relationship
id stays valid) and put back in the order the profile asks for, between generated titles, the table
of contents, the declaration page and freshly written sections, headers and footers.

Nothing may vanish silently: every child of ``w:body`` is accounted for. A block is emitted exactly
once (checked at the end); a marker between blocks (bookmark, comment range) travels with the next
block that is kept; a structure the build cannot place is refused up front (``preflight``).
The output is written to a temporary file in the same folder and replaces the old file only after
the self-check and the package check have passed.
"""
from __future__ import annotations

import copy
import io
import os
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from lxml import etree

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_analyzer import headings_without_parent
from thesis_format.analyze.docx_preflight import find_textboxes, open_docx, preflight
from thesis_format.analyze.docx_reader import BLOCK_TAGS, BODY_MARKER_TAGS, M, W, in_textbox, para_text
from thesis_format.build import docx_blocks as blocks_
from thesis_format.build.docx_citations import has_citation, superscript_citations
from thesis_format.build.docx_clean import StyleMap, clean_note_part, clean_paragraph, fix_numbering, replace_styles
from thesis_format.build.docx_package import drop_old_parts, drop_unreferenced_relationships, verify_package
from thesis_format.build.from_markdown import BuildResult
from thesis_format.build.selfcheck import selfcheck
from thesis_format.errors import BuildError, refuse_overwrite
from thesis_format.layout.declaration import add_declaration
from thesis_format.layout.footnotes import _AFTER_FOOTNOTE_PR
from thesis_format.layout.package import save_document
from thesis_format.layout.sections import SectionPlan, close_section
from thesis_format.layout.settings import apply_settings
from thesis_format.layout.styles import EQUATION_GAP_ID, style_id, text_style_id
from thesis_format.layout.toc import add_list, add_toc
from thesis_format.layout.xmlutil import append_to_body, new_paragraph, text_run
from thesis_format.profile import Profile
from thesis_format.report import BuildWarning
from thesis_format.structure import Structure, StructureError, load_structure, resolve_source

_TABLE_ROLES = {"table", "symbol_table", "equation", "discard"}
_HEADING_ROLES = ("heading_1", "heading_2", "heading_3", "conclusion", "references_heading", "acknowledgement",
                  "appendix_heading", "appendix_title")
_FRONT_ROLES = ("abstract", "abstract_en", "keywords", "keywords_en")


@dataclass
class DocxBuildResult(BuildResult):
    written: bool = True  # False when a check failed and the output file was not touched


@dataclass
class Item:
    index: int
    element: etree._Element
    role: str
    markers: list[etree._Element] = field(default_factory=list)  # bookmark and comment-range markers in front of it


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


def _check_fields(blocks: list[etree._Element], discarded: set[int]) -> None:
    """A field (a cross reference, a contents list) that runs over several blocks is kept or dropped as a whole."""
    stack: list[int] = []
    for n, block in enumerate(blocks, start=1):
        for node in block.iter(W + "fldChar"):
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                stack.append(n)
            elif kind == "end" and stack:
                start = stack.pop()
                if start != n and len({k in discarded for k in range(start, n + 1) if blocks[k - 1].tag != W + "tbl"}) > 1:
                    raise BuildError(
                        f"第 {start} 到第 {n} 个块之间有一个跨段落的域（目录、交叉引用等），其中有的块被丢弃、有的保留，"
                        "丢弃以后域会断开。请在 structure.json 里让这几个块都丢弃或都保留")


def _collect_items(structure: Structure, blocks: list[etree._Element], doc) -> tuple[list[Item], list[Item], list[etree._Element]]:
    """Kept items, dropped items and the markers after the last block. Every body child is accounted for.

    A bookmark or comment-range marker that stands between blocks belongs to the next block that is kept,
    so it keeps its place in the text even when the block next to it is dropped.
    """
    by_element = {id(b): (s.index, s.role) for s, b in zip(structure.blocks, blocks)}
    kept, dropped, pending = [], [], []
    for child in doc.element.body:
        if child.tag in BODY_MARKER_TAGS:
            pending.append(child)
        elif child.tag in BLOCK_TAGS:
            index, role = by_element[id(child)]
            if role == "discard":
                dropped.append(Item(index, child, role, pending))
            else:
                kept.append(Item(index, child, role, pending))
            pending = []
        elif child.tag != W + "sectPr":
            raise BuildError(f"正文里有没有登记去向的节点 {etree.QName(child).localname}")  # preflight refuses these
    carried: list[etree._Element] = []
    items = sorted(kept + dropped, key=lambda i: i.index)
    for item in items:
        carried += item.markers
        if item.role == "discard":
            item.markers = []
        else:
            item.markers, carried = carried, []
    return kept, dropped, carried + pending


def _split_front(items: list[Item]) -> tuple[dict[str, list[Item]], list[Item]]:
    """The abstract and the English abstract are *stretches* of the document, from the first to the last block
    that is theirs (text or keywords); a picture or table inside the stretch belongs to it."""
    spans: dict[str, tuple[int, int]] = {}
    for key, kw in (("abstract", "keywords"), ("abstract_en", "keywords_en")):
        found = [n for n, item in enumerate(items) if item.role in (key, kw)]
        if found:
            spans[key] = (found[0], found[-1])
    if len(spans) == 2 and not (spans["abstract"][1] < spans["abstract_en"][0] or spans["abstract_en"][1] < spans["abstract"][0]):
        raise BuildError("摘要和 ABSTRACT 的内容交错在一起，请在 structure.json 里把它们分开")
    front = {key: items[lo:hi + 1] for key, (lo, hi) in spans.items()}
    inside = {id(i) for group in front.values() for i in group}
    for group in front.values():
        for item in group:
            if item.role in _HEADING_ROLES or item.role in ("references_heading", "reference_item"):
                raise BuildError(f"第 {item.index} 个块（{item.role}）夹在摘要的正文和关键词之间，请检查它们的角色")
    return front, [i for i in items if id(i) not in inside]


_LEAD_ROLES = ("heading_1", "heading_2", "heading_3", "conclusion", "references_heading", "appendix_heading", "acknowledgement")


def _starts_symbols(items: list[Item], i: int) -> bool:
    """A level-1 heading starts the symbol list when a symbol table follows it before the next heading
    (a note may stand between the title and the table)."""
    if items[i].role != "heading_1":
        return False
    for later in items[i + 1:]:
        if later.role == "symbol_table":
            return True
        if later.role in _LEAD_ROLES:
            return False
    return False


def _group(items: list[Item]) -> list[_Unit]:
    units: list[_Unit] = []
    for i, item in enumerate(items):
        key = "symbols" if _starts_symbols(items, i) else {
            "heading_1": "chapter", "conclusion": "chapter", "references_heading": "references",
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
    roles = [(unit.lead.index, unit.lead.role) for unit in units if unit.key == "chapter"]
    for unit in units:
        if unit.key == "chapter":
            roles += [(item.index, item.role) for item in unit.items]
    roles.sort()
    for index in headings_without_parent(roles):
        raise BuildError(f"第 {index} 个块是三级标题，但它前面没有二级标题（缺少父级标题），编号会变成「1.0.1」。"
                         "请补上二级标题，或者在 structure.json 里改它的角色")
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
    return any(any(not in_textbox(n) for n in p.iter(tag)) for tag in (M + "oMath", W + "object", W + "drawing", W + "pict"))


class _Builder:
    def __init__(self, doc, profile: Profile, styles: StyleMap, labels: dict[int, str]):
        self.doc, self.profile, self.styles, self.labels = doc, profile, styles, labels
        self.warnings: list[BuildWarning] = []
        self.reference_count = 0
        self.emitted: Counter = Counter()  # block index -> how often it was put into the body
        self.last_tag = ""  # tag of the last block-level element that was put (two tables must not touch)
        self.unknown_width: list[int] = []  # equation objects (MathType) whose width cannot be estimated

    def warn(self, kind: str, item: Item | None, message: str) -> None:
        where = f"第 {item.index} 个块" if item else ""
        self.warnings.append(BuildWarning(kind, message, where))

    def put(self, element: etree._Element, item: Item | None = None) -> None:
        """Add ``element`` to the body; for an ``item``, its markers go first and the item is counted."""
        if item is not None:
            for marker in item.markers:
                append_to_body(self.doc, marker)
            self.emitted[item.index] += 1
        if element.tag == W + "tbl" and self.last_tag == W + "tbl":
            append_to_body(self.doc, new_paragraph(EQUATION_GAP_ID))  # Word would merge two tables that touch
        append_to_body(self.doc, element)
        self.last_tag = element.tag

    def cite(self, element: etree._Element) -> None:
        """Citation marks as superscript in a paragraph, or in every paragraph of a table (not in its text boxes)."""
        for p in ([element] if element.tag == W + "p" else element.iter(W + "p")):
            if not in_textbox(p):
                superscript_citations(p)

    def title(self, text: str, key: str = "heading_1") -> None:
        p = new_paragraph(style_id(key))
        p.append(text_run(text))
        self.put(p)

    # -- parts
    def abstract(self, key: str, stretch: list[Item]) -> None:
        """Title, then the stretch in its own order: text and keywords, and whatever stands between them."""
        self.title(self.profile.parts[key].title)
        kw_role = "keywords" if key == "abstract" else "keywords_en"
        other: list[Item] = []
        for item in stretch:
            if item.role in (key, kw_role):
                self.blocks(other)
                other = []
                if item.role == key:
                    clean_paragraph(item.element, text_style_id("body", math=_has_inline_object(item.element)), self.styles,
                                    keep_numbering=True)
                else:
                    clean_paragraph(item.element, style_id("keywords"), self.styles)
                    blocks_.bold_keywords_label(item.element)
                self.put(item.element, item)
            else:
                other.append(item)
        self.blocks(other)

    def heading(self, item: Item, key: str, level: int, label: str) -> None:
        """Format one heading: its hand-typed number is replaced by ``label``."""
        clean_paragraph(item.element, style_id(key), self.styles)
        number, _ = blocks_.renumber_heading(item.element, level, label, self.profile.numbering.heading_separator)
        if number and not _same_number(number, label):
            self.warn("heading", item, f"初稿写的编号是「{number}」，按顺序重新编号成「{label}」。"
                      "图、表、公式的编号和正文里的引用不会跟着改，请核对是否对得上")
        self.put(item.element, item)

    def chapter(self, unit: _Unit) -> None:
        lead = unit.lead
        if lead.role == "conclusion":
            clean_paragraph(lead.element, style_id("heading_1"), self.styles)
            blocks_.retitle(lead.element, f"{self.labels[lead.index]}{self.profile.numbering.heading_separator}"
                            f"{self.profile.parts['conclusion'].title}")
            self.put(lead.element, lead)
        else:
            self.heading(lead, "heading_1", 1, self.labels[lead.index])
        self.blocks(unit.items, chapter=True)

    def simple_title(self, item: Item, key: str) -> None:
        clean_paragraph(item.element, style_id("heading_1"), self.styles)
        blocks_.retitle(item.element, self.profile.parts[key].title)
        self.put(item.element, item)

    def references(self, unit: _Unit) -> None:
        self.simple_title(unit.lead, "references")
        for item in unit.items:
            if item.role != "reference_item":
                raise BuildError(f"第 {item.index} 个块在「参考文献」下面，只能放参考文献条目（reference_item），现在是 {item.role}")
            self.reference_count += 1
            number = blocks_.format_reference(item.element, self.profile, self.styles, self.reference_count)
            if number != self.reference_count:
                self.warn("reference", item, f"参考文献编号是 [{number}]，按顺序应为 [{self.reference_count}]。编号保留初稿的写法，请核对正文引用")
            self.put(item.element, item)

    def appendix(self, unit: _Unit) -> None:
        """"附录A" in a Heading 1 paragraph; the title follows in its own paragraph.

        When the draft wrote both in one paragraph, that paragraph becomes the title (the label is cut off
        its front), so whatever is in the title (link, bookmark, comment) stays in it.
        """
        lead = unit.lead
        _, rest = _appendix_parts(lead)
        label_text = self.labels[lead.index]
        if rest:
            label = new_paragraph(style_id("heading_1"))
            label.append(text_run(label_text))
            self.put(label, lead)
            clean_paragraph(lead.element, style_id("appendix_title"), self.styles)
            blocks_.split_appendix_title(lead.element)
            self.put(lead.element)
        else:
            clean_paragraph(lead.element, style_id("heading_1"), self.styles)
            blocks_.retitle(lead.element, label_text)
            self.put(lead.element, lead)
        self.blocks(unit.items, appendix=True)

    def acknowledgement(self, unit: _Unit) -> None:
        self.simple_title(unit.lead, "acknowledgement")
        self.blocks(unit.items)

    def symbols(self, unit: _Unit) -> None:
        self.simple_title(unit.lead, "symbols")
        self.blocks(unit.items)

    # -- blocks inside a chapter, an appendix, the acknowledgement, the symbol list or an abstract
    def blocks(self, items: list[Item], *, appendix: bool = False, chapter: bool = False) -> None:
        last = ""
        for item in items:
            role, p = item.role, item.element
            after_table = last == "table"
            put = p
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
                if blocks_.floating_pictures(p):
                    self.warn("picture", item, "这张图片是浮动的（锚定在段落上），位置没有改动，请在 WPS 里核对")
            elif role in ("figure_caption", "table_caption"):
                clean_paragraph(p, style_id(role), self.styles)
                self.cite(p)
            elif role in ("table", "symbol_table"):
                marked = blocks_.marked_header_rows(p)
                header_rows = blocks_.restyle_table(p, self.profile, self.styles)
                self.cite(p)
                if header_rows > max(marked, 1):
                    self.warn("table", item, f"表头按 {header_rows} 行处理（根据合并单元格推断，初稿里标记的是 {marked} 行），请在 WPS 里核对表头线的位置")
                if role == "symbol_table":
                    self.warn("table", item, "主要符号说明表保持初稿里的顺序，规范 3.4 要求按英文字母排序，请在 WPS 里核对")
            elif role == "equation":
                put = self.equation(item)
            else:
                raise BuildError(f"第 {item.index} 个块：{role} 不能出现在这个位置")
            self.put(put, item)
            last = "table" if role == "table" else role

    def equation(self, item: Item) -> etree._Element:
        """Format a formula block. Returns the element that goes into the body (the table of a wide formula, or the paragraph)."""
        p = item.element
        if not blocks_.has_formula(p):
            raise BuildError(f"第 {item.index} 个块的角色是公式（equation），但里面没有公式。"
                             "请在 structure.json 里把它改成 body 或别的角色")
        if p.tag == W + "tbl":
            for message in blocks_.restyle_equation_table(p, self.profile, self.styles):
                self.warn("equation", item, message)
            return p
        clean_paragraph(p, style_id("equation"), self.styles)
        width = blocks_.omml_width_mm(p, self.profile)
        if width is None:
            self.unknown_width.append(item.index)
        elif width > self.profile.equation.wide_threshold.mm():
            wide = blocks_.wide_equation_table(p, self.profile, self.styles)
            if wide is not None:
                for message in wide[1]:
                    self.warn("equation", item, message)
                return wide[0]
            self.warn("equation", item, "公式可能比半个版心还宽，但它的结构没法换成三列表格，请在 WPS 里处理")
        for message in blocks_.layout_equation(p, self.profile, self.styles):
            self.warn("equation", item, message)
        return p


def _same_number(hand: str, label: str) -> bool:
    """Does the hand-typed number say the same as the generated label (第3章 / 第三章 / 3.1 / (一))?"""
    typed, wanted = pat.numbers_in(hand), pat.numbers_in(label)
    return typed == wanted or (len(typed) == 1 and bool(wanted) and typed[-1] == wanted[-1])


def missing_parts(profile: Profile, front: dict[str, list[Item]], units: list[_Unit]) -> list[tuple[str, bool]]:
    """What a complete thesis has and this draft lacks: ``(message, nothing of it will be written)`` in the order of the thesis.

    Checked: the abstract (text and keywords), the English abstract, the chapters, the conclusion, the
    references and the acknowledgement. The appendices and the symbol list are optional.
    """
    out: list[tuple[str, bool]] = []
    for key, kw_role in (("abstract", "keywords"), ("abstract_en", "keywords_en")):
        have = {item.role for item in front.get(key, [])}
        names = {key: "正文", kw_role: "关键词"}
        absent = [role for role in (key, kw_role) if role not in have]
        if absent:
            out.append((f"{profile.parts[key].title}的{'、'.join(names[r] for r in absent)}（角色 {'、'.join(absent)}）", len(absent) == 2))
    chapters = [u for u in units if u.key == "chapter"]
    for label, role, present in (
        ("正文章节", "heading_1", any(u.lead.role == "heading_1" for u in chapters)),
        ("结论", "conclusion", any(u.lead.role == "conclusion" for u in chapters)),
        (profile.parts["references"].title, "references_heading", any(u.key == "references" for u in units)),
        (profile.parts["acknowledgement"].title, "acknowledgement", any(u.key == "acknowledgement" for u in units)),
    ):
        if not present:
            out.append((f"{label}（角色 {role}）", True))
    return out


def _plan_parts(profile: Profile, builder: _Builder, front: dict[str, list[Item]], units: list[_Unit],
                lists: list[str]) -> list[_Part]:
    parts: list[_Part] = []
    by_key: dict[str, list[_Unit]] = {}
    for unit in units:
        by_key.setdefault(unit.key, []).append(unit)

    for key in profile.front_order:
        header = profile.part_header(key)
        if key in ("abstract", "abstract_en"):
            if not front.get(key):
                continue  # nothing of it in the draft (the missing part was reported before)
            parts.append(_Part("front", header, lambda k=key: builder.abstract(k, front[k])))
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
                parts.append(_Part("body", _appendix_header(unit, builder), lambda u=unit: builder.appendix(u)))
        elif key == "acknowledgement":
            for unit in by_key.get("acknowledgement", []):
                parts.append(_Part("body", profile.part_header("acknowledgement"),
                                   lambda u=unit: builder.acknowledgement(u)))
        elif key == "declaration":
            parts.append(_Part("body", profile.part_header("declaration"), lambda: add_declaration(builder.doc, profile)))
    return parts


def _appendix_header(unit: _Unit, builder: _Builder) -> str:
    """The right-hand header of an appendix: its title, whether it is in the heading paragraph or in the next one."""
    _, rest = _appendix_parts(unit.lead)
    if not rest:
        rest = next((para_text(i.element).strip() for i in unit.items if i.role == "appendix_title"), "")
    return rest or builder.labels[unit.lead.index]


def _anchors_lost(element: etree._Element) -> list[str]:
    lost = []
    if any(next(element.iter(W + t), None) is not None for t in ("commentReference", "commentRangeStart", "commentRangeEnd")):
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


def _drop_section_references(doc) -> None:
    """The body is taken apart, so the old section properties go with it; the one at the end of the body is
    cleared here (the others sat in the paragraphs that were cleaned). No header or footer reference survives."""
    for sect in doc.element.body.iter(W + "sectPr"):
        for ref in list(sect.findall(W + "headerReference")) + list(sect.findall(W + "footerReference")):
            sect.remove(ref)


def _save_checked(doc, output: Path, profile: Profile, plans: list[SectionPlan], lists: list[str]) -> tuple[list[str], bool]:
    """Write to a temporary file next to ``output``, check it, and only then replace ``output`` (atomically)."""
    output.parent.mkdir(parents=True, exist_ok=True)
    temporary = output.with_name(f".{output.name}.{os.getpid()}.tmp")
    try:
        save_document(doc, temporary)
        problems = selfcheck(temporary, profile, plans, lists) + verify_package(temporary)
        if problems:
            return problems, False
        os.replace(temporary, output)
        return [], True
    finally:
        temporary.unlink(missing_ok=True)


def build_from_docx(structure_path: Path, profile: Profile, output: Path, lists: list[str] | None = None,
                    partial: bool = False) -> DocxBuildResult:
    refuse_overwrite(output, structure_path)
    structure = load_structure(structure_path)
    source = resolve_source(structure, structure_path)
    refuse_overwrite(output, source)
    lists = list(structure.options.lists if lists is None else lists)
    bad = [x for x in lists if x not in ("figures", "tables", "symbols")]
    if bad:
        raise BuildError(f"lists 只能取 figures、tables、symbols，收到 {bad}")

    doc = open_docx(io.BytesIO(source.read_bytes()))  # the original file is only read; this is the copy
    notices = preflight(doc)  # tracked changes and structures that cannot be placed stop the run first
    pending = structure.needs_review()
    if pending:
        listing = "\n".join(f"  第 {b.index} 个块 {b.role}（{b.confidence}）：{b.text}" for b in pending)
        raise BuildError(
            f"还有 {len(pending)} 个块的置信度低于 0.8，需要先确认：\n{listing}\n"
            "请在 structure.json 里把 role 改对（或者认可现在的 role），再把这些块的 confirmed 设为 true")
    blocks = [c for c in doc.element.body if c.tag in BLOCK_TAGS]
    _check_structure(structure, blocks)
    warnings = [BuildWarning("comment", n) for n in notices]
    warnings += [BuildWarning("textbox", "文本框或形状里的文字没有套用格式，请在 WPS 里手动检查", f"第 {i} 个块")
                 for i in find_textboxes(doc)]

    kept, dropped, trailing = _collect_items(structure, blocks, doc)
    _check_fields(blocks, {item.index for item in dropped})
    for item in dropped:
        lost = _anchors_lost(item.element)
        if lost:
            warnings.append(BuildWarning("discard", f"被丢弃的内容里有{'、'.join(lost)}，它们失去了在正文里的位置", f"第 {item.index} 个块"))
    titles = [i for i in kept if i.role in _HEADING_ROLES and has_citation(para_text(i.element))]
    if titles:
        listing = "\n".join(f"  第 {i.index} 个块：{para_text(i.element).strip()}" for i in titles)
        raise BuildError(f"各级标题里不能有引用标注，程序不自动改，请在初稿里改掉再重新运行：\n{listing}")

    front, rest = _split_front(kept)
    units = _group(rest)
    present = {"figures": any(i.role == "figure_caption" for i in kept),
               "tables": any(i.role == "table_caption" for i in kept)}
    empty = [x for x in lists if present.get(x) is False]
    lists = [x for x in lists if x not in empty]
    for key in empty:
        what = "图" if key == "figures" else "表"
        warnings.append(BuildWarning("lists", f"设置了{what}清单，但初稿里没有{what}题，已不生成{what}清单页"))
    omitted: set[int] = set()
    if "symbols" not in lists:
        for unit in (u for u in units if u.key == "symbols"):
            omitted |= {unit.lead.index} | {i.index for i in unit.items}
            warnings.append(BuildWarning("lists", f"初稿里有主要符号说明（第 {unit.lead.index} 个块起），但没有选择 symbols，已省略"))
    labels = _heading_labels(profile, units)
    missing = missing_parts(profile, front, units)
    if missing and not partial:
        raise BuildError("初稿里缺少" + "；".join(message for message, _ in missing)
                         + "。只处理部分章节的草稿，请加 --partial；否则请检查有没有识别漏，或者补上")
    warnings += [BuildWarning("part", "初稿里缺少" + message + ("，已跳过" if skipped else "")) for message, skipped in missing]

    # take the body apart: the blocks are put back, formatted, in the order of the profile
    body = doc.element.body
    for child in list(body):
        if child.tag != W + "sectPr":
            body.remove(child)
    old_settings = copy.deepcopy(doc.settings.element)
    styles = replace_styles(doc, profile)
    fix_numbering(doc, styles)
    _clean_notes(doc, styles)
    _drop_section_references(doc)
    drop_old_parts(doc)

    builder = _Builder(doc, profile, styles, labels)
    builder.warnings = warnings
    parts = _plan_parts(profile, builder, front, units, lists)

    plans: list[SectionPlan] = []
    previous_group = None
    for n, part in enumerate(parts):
        part.emit()
        if n == len(parts) - 1:
            for marker in trailing:
                append_to_body(doc, marker)
        fmt = profile.page_numbers.front_format if part.group == "front" else profile.page_numbers.body_format
        plan = SectionPlan(part.group, part.header, fmt, 1 if part.group != previous_group else None)
        previous_group = part.group
        close_section(doc, plan, profile, last=n == len(parts) - 1, warnings=builder.warnings)
        plans.append(plan)

    wrong = sorted(i.index for i in kept if i.index not in omitted and builder.emitted[i.index] != 1)
    if wrong:
        raise BuildError(f"内部错误：第 {wrong} 个块没有恰好输出一次（输出次数 {[builder.emitted[i] for i in wrong]}），"
                         "为了不丢内容，没有生成文件。请把初稿和 structure.json 一起报告")
    if builder.unknown_width:
        where = "、".join(str(i) for i in builder.unknown_width)
        builder.warnings.append(BuildWarning("equation", f"第 {where} 个块的公式是公式对象（比如 MathType），没法估计宽度，"
                                             "请在 WPS 里核对有没有超出版心、编号有没有被挤到下一行"))

    apply_settings(doc, profile)
    _restore_note_settings(doc, old_settings)
    drop_unreferenced_relationships(doc.part, doc.element)
    settings_part = next(rel.target_part for rel in doc.part.rels.values() if rel.reltype == RT.SETTINGS)
    drop_unreferenced_relationships(settings_part, settings_part.element)
    problems, written = _save_checked(doc, output, profile, plans, lists)
    return DocxBuildResult(output, builder.warnings, plans, problems, lists, written)
```

```python path=src/thesis_format/build/docx_audit.py
"""Check, after a build, that the text of the draft is all in the output: no paragraph lost, added, changed or moved.

``python -m thesis_format.build.docx_audit structure.json output.docx [--lists figures,tables]`` prints every difference
and exits with 1 when there is any (0 when the text is the same). The expected order is the one the build writes: the
abstract and the English abstract, the symbol list, the chapters, then the references, appendices and acknowledgement
as the profile orders them. Headings, reference entries, equations and the generated pages are not compared:
the build changes them on purpose.

What the audit covers, and what it does not (it prints this too, so "一致" is not read as "everything is the same"):
it compares the *text* of paragraphs and of table cells. Pictures, formulas, embedded objects and the anchors
(bookmarks, comment ranges, hyperlinks, notes) are not text: ``build`` checks those with ``verify_package`` and the
relationship checks, and a person looks at them in WPS.
"""
from __future__ import annotations

import argparse
import difflib
import sys
from pathlib import Path

from docx import Document

from thesis_format.analyze.docx_reader import BLOCK_TAGS, W, in_textbox, para_text
from thesis_format.build.from_docx import _collect_items, _group, _split_front
from thesis_format.profile import Profile, load_profile
from thesis_format.structure import load_structure, resolve_source

#: roles whose paragraph text the build leaves as it is, and the styles they get
TEXT_ROLES = ("body", "list_item", "abstract", "abstract_en", "keywords", "keywords_en", "figure_caption", "table_caption")
TEXT_STYLES = {"ThesisBody", "ThesisBodyMath", "ThesisBodyAfterTable", "ThesisAppendixBody", "ThesisKeywords",
               "FigureCaption", "TableCaption"}


def _cells(table) -> list[str]:
    return [para_text(p) for p in table.iter(W + "p") if not in_textbox(p)]


def expected_in_output_order(structure_path: Path, profile: Profile, lists: list[str] | None = None):
    """``(paragraph texts, table cell texts per table)`` the output should hold, in the order the build writes them."""
    structure = load_structure(structure_path)
    doc = Document(str(resolve_source(structure, structure_path)))
    blocks = [c for c in doc.element.body if c.tag in BLOCK_TAGS]
    kept, _, _ = _collect_items(structure, blocks, doc)
    lists = list(structure.options.lists if lists is None else lists)
    front, rest = _split_front(kept)
    units = _group(rest)
    ordered = []  # lists of items, in output order
    for key in profile.front_order:
        if key in front:
            ordered.append(front[key])
        elif key == "symbols" and "symbols" in lists:
            ordered += [[u.lead, *u.items] for u in units if u.key == "symbols"]
    ordered += [[u.lead, *u.items] for u in units if u.key == "chapter"]
    for key in profile.back_order:
        wanted = {"references": "references", "appendix": "appendix", "acknowledgement": "acknowledgement"}.get(key)
        ordered += [[u.lead, *u.items] for u in units if u.key == wanted]
    items = [item for group in ordered for item in group]
    texts = [para_text(i.element) for i in items if i.role in TEXT_ROLES]
    tables = [_cells(i.element) for i in items if i.role in ("table", "symbol_table")]
    return texts, tables


def actual_in_output(output: Path):
    body = Document(str(output)).element.body
    texts, tables = [], []
    for child in body:
        if child.tag == W + "p":
            style = child.find(f"{W}pPr/{W}pStyle")
            if style is not None and style.get(W + "val") in TEXT_STYLES:
                texts.append(para_text(child))
        elif child.tag == W + "tbl":
            first = child.find(f".//{W}p/{W}pPr/{W}pStyle")
            if first is not None and first.get(W + "val") == "TableText":  # the equation tables have their own cell styles
                tables.append(_cells(child))
    return texts, tables


def _short(texts: list[str]) -> str:
    shown = "；".join(t if len(t) <= 30 else t[:29] + "…" for t in texts[:3])
    return shown + (f"（共 {len(texts)} 段）" if len(texts) > 3 else "")


def audit(structure_path: Path, output: Path, profile: Profile, lists: list[str] | None = None) -> list[str]:
    """Differences between the text the draft should leave in the output and the text that is there (empty: the same)."""
    expected, expected_tables = expected_in_output_order(structure_path, profile, lists)
    actual, actual_tables = actual_in_output(output)
    problems = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, expected, actual, autojunk=False).get_opcodes():
        if tag != "equal":
            problems.append(f"正文段落不一致：初稿第 {i1 + 1}～{i2} 段「{_short(expected[i1:i2])}」，副本第 {j1 + 1}～{j2} 段「{_short(actual[j1:j2])}」")
    if len(expected_tables) != len(actual_tables):
        problems.append(f"表格数不一致：初稿 {len(expected_tables)} 张，副本 {len(actual_tables)} 张")
    for n, (before, after) in enumerate(zip(expected_tables, actual_tables), start=1):
        if before != after:
            problems.append(f"第 {n} 张表格的单元格文字不一致：初稿 {before}，副本 {after}")
    return problems


COVERAGE = ("覆盖：段落文字（正文、列表项、摘要、关键词、图题、表题）和表格单元格文字，按输出顺序逐个比较。"
            "不覆盖：图片、公式、嵌入对象、书签、批注范围、超链接、脚注，它们由 build 的包检查负责，也要在 WPS 里人工核对。")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="python -m thesis_format.build.docx_audit",
                                     description="核对排版副本里的文字和初稿一致（顺序、单元格都核对），有差异时退出码是 1")
    parser.add_argument("structure")
    parser.add_argument("output")
    parser.add_argument("--school", default="bigc")
    parser.add_argument("--lists", help="build 时用的 --lists（和 structure.json 里的不同时才需要）")
    args = parser.parse_args(argv)
    lists = [x for x in args.lists.split(",") if x] if args.lists is not None else None
    problems = audit(Path(args.structure), Path(args.output), load_profile(args.school), lists)
    for problem in problems:
        print(problem)
    texts, tables = expected_in_output_order(Path(args.structure), load_profile(args.school), lists)
    print(COVERAGE)
    print(f"文字对账：{len(texts)} 段、{len(tables)} 张表格，{'有 ' + str(len(problems)) + ' 处差异' if problems else '一致'}")
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_build_docx.py tests/word_draft/test_problem_drafts.py tests/word_draft/test_audit.py -q`
Expected: `73 passed, 4 skipped`（跳过的是需要 XSD 的 schema 校验）。

Run: `OOXML_XSD_DIR=$(cat <临时目录>/p1_xsd_dir) uv run pytest tests/word_draft/test_build_docx.py -q`
Expected: `55 passed`，含 schema 校验。

- [ ] **Step 5: 跑 word_draft 的全部测试，确认前面几个任务没被破坏**

Run: `uv run pytest tests/word_draft -q`
Expected: `283 passed, 10 skipped`（P3 前面八个任务的全部测试，`test_cli_docx.py` 在下一个任务里才有）。

- [ ] **Step 6: 提交**

```bash
git add src/thesis_format/build/from_docx.py \
  src/thesis_format/build/docx_audit.py \
  tests/word_draft/test_build_docx.py \
  tests/word_draft/test_problem_drafts.py \
  tests/word_draft/test_audit.py
git commit -m "feat(build): build a thesis from a Word draft in a copy of the file" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 9: 命令行：analyze 认 .docx，build 按源文件类型分派

`analyze` 按扩展名分派：`.md`、`.markdown` 走 Markdown，`.docx` 走新的 `analyze_docx`，其他报错退出码 2。`build` 读 `structure.json` 里的 `source`，是 `.docx` 就走 `build_from_docx`，否则走 `build_from_markdown`；新增 `--partial`，只对 Word 初稿有意义，对 Markdown 用会退出码 2。沿用 P2 的约定：错误用中文打印到 stderr 退出码 1，警告打印到 stderr，覆盖保护和 sha256 校验在各自的 `build` 函数里。

打不开的 `.docx` 已经由 `open_docx` 转成 `BuildError`：不是 ZIP、缺 `[Content_Types].xml`、XML 损坏，三种都是中文报错、退出码 1、不生成输出，所以 `main` 不需要再认 python-docx 的异常。Word 的 build 检查失败时（`written` 是 `False`）CLI 打印每条问题，再说「没有写出 …（原来的文件没有动）」，不打印「已生成」。analyze 打印低置信度的块时，Word 初稿说「第 N 个块」，Markdown 仍然说「第 N 行」。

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


def test_a_broken_package_is_a_chinese_error_with_exit_code_one_and_no_output(tmp_path, capsys, make_draft):
    import zipfile

    from docx import Document
    from docx_samples import edit_part

    no_types = tmp_path / "no_types.docx"
    with zipfile.ZipFile(no_types, "w") as z:
        z.writestr("word/document.xml", "<w:document/>")
    plain = tmp_path / "plain.docx"
    Document().save(str(plain))
    broken_xml = edit_part(plain, tmp_path / "broken.docx", "word/document.xml", lambda xml: xml[:200])
    not_zip = tmp_path / "not_zip.docx"
    not_zip.write_bytes(b"x")
    for path in (no_types, broken_xml, not_zip):
        assert main(["analyze", str(path), "-o", str(tmp_path / "s.json")]) == 1, path.name
        err = capsys.readouterr().err
        assert "不是有效的 .docx 文件" in err and "Traceback" not in err, path.name
        assert not (tmp_path / "s.json").exists()
    # a draft that was fine at analyze time and is broken at build time
    draft = make_draft()
    main(["analyze", str(draft), "-o", str(tmp_path / "s2.json")])
    capsys.readouterr()
    (tmp_path / "s2.json").write_text((tmp_path / "s2.json").read_text(encoding="utf-8").replace('"confirmed": false', '"confirmed": true'), encoding="utf-8")
    draft.write_bytes(b"x")  # changed after analyze: the hash check comes first
    assert main(["build", str(tmp_path / "s2.json"), "--school", "bigc", "-o", str(tmp_path / "o.docx")]) == 1
    assert "重新运行 analyze" in capsys.readouterr().err and not (tmp_path / "o.docx").exists()


def test_a_failed_check_prints_the_problems_and_says_nothing_was_written(make_draft, tmp_path, capsys, monkeypatch):
    from thesis_format.build import from_docx

    draft = make_draft()
    main(["analyze", str(draft), "-o", str(tmp_path / "s.json")])
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    for block in data["blocks"]:
        block["confirmed"] = True
    (tmp_path / "s.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    monkeypatch.setattr(from_docx, "verify_package", lambda path: ["注入的问题"])
    capsys.readouterr()
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "o.docx")]) == 1
    captured = capsys.readouterr()
    assert "自检未通过：注入的问题" in captured.err and "没有写出" in captured.err and "已生成" not in captured.out
    assert not (tmp_path / "o.docx").exists()
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/test_cli_analyze.py tests/word_draft/test_cli_docx.py -q`
Expected: FAIL：`9 failed, 8 passed`。失败的是 `test_cli_analyze.py` 里新的两个（`.txt` 的报错文字不对、坏 `.docx` 退出码是 2），和 `test_cli_docx.py` 的 7 个（analyze 还说「Word 初稿的识别还没有实现」，build 不认 `--partial`）。

- [ ] **Step 3: 写实现**

下面是 `cli.py` 的完整新内容（比 P2 多了 `.docx` 分派、`--partial`、检查失败时不说「已生成」）：

```python path=src/thesis_format/cli.py
"""Command line entry point for thesis-format."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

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
    written = getattr(result, "written", True)  # a Word build writes nothing when its checks fail
    if written:
        print(f"已生成 {result.path}：{len(result.plans)} 节")
    for warning in result.warnings:
        print(f"警告 {warning}", file=sys.stderr)
    if result.problems:
        for problem in result.problems:
            print(f"自检未通过：{problem}", file=sys.stderr)
        if not written:
            print(f"没有写出 {result.path}（原来的文件没有动）。", file=sys.stderr)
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
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/test_cli_analyze.py tests/word_draft/test_cli_docx.py tests/test_cli_build.py -q`
Expected: `22 passed`（`test_cli_build.py` 的 5 个是 P2 的 build 测试，Markdown 路线不受影响）。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/cli.py \
  tests/test_cli_analyze.py \
  tests/word_draft/test_cli_docx.py
git commit -m "feat(cli): analyze and build accept Word drafts" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 10: 收尾验证：全量测试、schema 校验、用命令行把样本草稿完整走一遍

这个任务不写代码，是在交给用户之前自己先把整条路走一遍：全量测试（含 P2 的 471 个）、schema 校验、再用真正的命令行跑一次（和用户之后会做的一样：analyze、确认、build），并且用文字对账命令做「内容有没有丢」的检查。这几条命令在人工检查点里也要用。

确认低置信度的块时，脚本先**断言低置信度的块恰好是预期的那一个**，再改它，不会把别的块顺手改成 `heading_3`。`--lists` 的值是 structure.json 里已有的清单加上要加的（`figures,tables`），不会把 analyze 识别出来的 `symbols` 覆盖掉。

- [ ] **Step 1: 跑全量测试**

Run: `uv run pytest -q`
Expected: `762 passed, 11 skipped`（跳过的 11 个是需要 XSD 的 schema 测试：P2 的 1 个、P3 的 10 个）。

Run: `OOXML_XSD_DIR=$(cat <临时目录>/p1_xsd_dir) uv run pytest -q`
Expected: `773 passed`。

- [ ] **Step 2: 用命令行走一遍样本草稿**

下面这一段在临时目录里生成样本草稿，跑 analyze，按真人的做法把唯一的低置信度块（「实验设置」）改成 `heading_3` 并确认，再 build，然后做检查：
1. 列出所有被 `discard` 的块（「内容有没有丢」的第一道检查：这些必须是封面、旧目录、旧声明页，没有正文）；
2. **文字对账**：按输出顺序核对初稿里应该保留的段落和表格单元格，**有差异命令就以退出码 1 失败**（脚本开头的 `set -e` 会让整段停下来）；
3. 包的关系、内容类型、书签、批注、脚注的一致性。

Run（在仓库根目录）：

```bash
set -e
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
low = [b for b in data["blocks"] if b["confidence"] < 0.8]
assert [b["text"] for b in low] == ["实验设置"], [(b["index"], b["text"], b["confidence"]) for b in low]
low[0]["role"], low[0]["confirmed"] = "heading_3", True
json.dump(data, open(path, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
EOF
LISTS=$(uv run python - "$WORK/structure.json" figures,tables <<'EOF'
import json, sys
have = json.load(open(sys.argv[1], encoding="utf-8"))["options"]["lists"]
want = [x for x in sys.argv[2].split(",") if x]
print(",".join(dict.fromkeys(have + want)))
EOF
)
echo "lists=$LISTS"
uv run thesis-format build "$WORK/structure.json" --school bigc -o "$WORK/初稿_排版.docx" --lists "$LISTS"
echo "--- 被丢弃的块"
uv run python - "$WORK/structure.json" <<'EOF'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
for b in data["blocks"]:
    if b["role"] == "discard" and b["text"].strip():
        print(f'{b["index"]:>4}  {b["confidence"]:.2f}  {b["text"]}')
EOF
echo "--- 文字对账"
uv run python -m thesis_format.build.docx_audit "$WORK/structure.json" "$WORK/初稿_排版.docx" --lists "$LISTS"
echo "--- 包的一致性"
uv run python -c "import sys; from pathlib import Path; from thesis_format.build.docx_package import verify_package; problems = verify_package(Path(sys.argv[1])); print(problems or '关系、内容类型和锚点一致'); sys.exit(1 if problems else 0)" "$WORK/初稿_排版.docx"
```

Expected: 依次看到：`lists=figures,tables`；analyze 打印 `已写入 …：56 个块，清单：无`、`提示：初稿里有 1 条批注，批注会保留在副本里。`、`有 1 个块置信度低于 0.8` 和 `第 40 个块 heading_2（0.5）：实验设置`；build 打印三条警告（`[comment]`、`[table] 第 32 个块: 表头按 2 行处理`、`[equation]` 一条：第 36 个块的公式是公式对象，宽度未知）、`已生成 …：12 节` 和 `自检通过`；被丢弃的块列出 14 行文字：封面三行、`摘 要`、`ABSTRACT`、`目 录`、三条旧目录条目、`独创性声明` 到 `本人完全了解…` 五行；`覆盖：段落文字（…）和表格单元格文字…不覆盖：图片、公式、嵌入对象、书签、批注范围、超链接、脚注…`，随后 `文字对账：20 段、1 张表格，一致`；最后一行 `关系、内容类型和锚点一致`。整段退出码是 0。

- [ ] **Step 3: 确认工作区干净**

Run: `git status --short`
Expected: 没有输出：所有文件都在前面的任务里提交过了，临时目录里的样本草稿不在仓库里。

### Task 11: 人工检查点：请用户拿自己的真实初稿，在 WPS 里核对

**这个任务不写代码。** 前面的测试证明结构对、关系完好、文字没丢、命令跑得通；证明不了真实初稿上识别得准不准、页面上看着对不对、真实的 MathType 对象有没有被碰坏，更证明不了渲染。下面是请用户做的事和一份逐项清单。**这一步通过之前，不要开始 P4。**

**记录规则**（本机只有 WPS）：清单里每一项要分别记「软件和版本」和「结果」，结果只有三种：**对**、**不对**、**未验证**。没有在某个软件里做过的项，那个软件一栏一律写**未验证**，不能留空，也不能因为 WPS 上对了就当成 Word、LibreOffice 也对。Word 一栏和 LibreOffice 一栏本机都是未验证，除非用户另外找到机器做了。

**Files:**
- 要核对的文件：用户自己的初稿，`structure.json`，排版副本
- 要写的记录：`docs/reports/p3-manual-check.md`
- 参照：设计文档 §6.1、§7、§10，P2 的 `docs/reports/p2-manual-check.md`

- [ ] **Step 1: 请用户准备一份真实初稿**

请用户选一份**自己的真实 Word 初稿**，最好是开题报告或者一章草稿，要包含：图片、MathType 公式（真的用 MathType 保存过的，不是只有 Word 公式）、表格（最好有合并单元格和跨页的长表）、脚注、批注、手打的编号。条件：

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

Expected: 打印块数、提示（批注、文本框、没识别到的部分、缺父级的三级标题）和所有置信度低于 0.8 的块（`第 N 个块 角色（置信度）：文字`）。有修订、`w:altChunk`、普通内容控件时会报错并写明位置，请用户先处理。

然后请用户和你一起看 `structure.json`：

- 每个低置信度的块，问用户它实际是什么，把 `role` 改对，`confirmed` 设为 `true`。认可分析结果也要把 `confirmed` 设为 `true`，否则 build 不会运行。「1.5 倍提升」这类被当成标题的句子、「图1-1 给出了…」这类被当成图题的句子，现在都会在这里出现（0.6、0.7），改成 `body`。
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

`--lists` 要把 structure.json 里 `options.lists` 已有的清单（比如 analyze 识别出的 `symbols`）一起带上，只加图清单、表清单会让整张符号表被省略。下面第一条命令把已有的和要加的合并起来：

Run（在仓库根目录）：

```bash
LISTS=$(uv run python - trial/structure.json figures,tables <<'EOF'
import json, sys
have = json.load(open(sys.argv[1], encoding="utf-8"))["options"]["lists"]
want = [x for x in sys.argv[2].split(",") if x]
print(",".join(dict.fromkeys(have + want)))
EOF
)
echo "lists=$LISTS"
uv run thesis-format build trial/structure.json --school bigc -o trial/初稿_排版.docx --lists "$LISTS"
uv run python -m thesis_format.build.docx_audit trial/structure.json trial/初稿_排版.docx --lists "$LISTS"
```

Expected: `已生成 …`，警告逐条看（图片太宽、浮动图片、文本框、公式对象宽度未知、公式可能太宽、编号对不上、表头行数、参考文献编号不连续、符号表顺序），最后 `自检通过`；文字对账打印 `一致`。**对账有差异时命令退出码是 1，打印每一处**：差异可能是用户在 structure.json 里改了角色造成的，也可能是 bug，请逐条判断。build 的自检失败时命令说「没有写出 …（原来的文件没有动）」，这时不要在旧文件上继续核对。加 `--partial` 的情形下会多出 `[part]` 警告。

- [ ] **Step 4: 用户在 WPS 里打开排版副本，逐项核对**

请用户：打开 `初稿_排版.docx`，弹出「更新域」就选「是」；Ctrl+A、F9 更新全部域（目录选「更新整个目录」）；再和原稿并排打开，逐项核对下面的清单。不对的项记下项号、截图、在哪一页，**不要在副本里手改**。下面所有项都是 **【需在 WPS 里人工核对】**，预期是按配置推出来的，不是渲染出来的。每项按上面的记录规则写「软件和版本、结果」，Word、LibreOffice 没做的写「未验证」。

**A. 内容有没有丢**

| # | 项目 | 怎么看 | 预期 |
|---|---|---|---|
| A1 | 被丢弃的块 | 步骤 2 里列出的清单，对照原稿 | 只有封面、旧目录、旧声明页、空段落；没有正文、没有图、没有表 |
| A2 | 文字对账 | 步骤 3 的命令输出 | `一致`，退出码 0；差异逐条解释清楚 |
| A3 | 逐章翻 | 原稿和副本并排，从头翻到尾 | 每一段、每一张图、每一张表、每一条脚注都在；顺序和原稿一致（摘要、目录、各章、结论、参考文献、附录、致谢、声明按配置排，原稿里顺序不同的会被调整）；摘要里的图表还在摘要里；符号表后面的说明还在 |
| A4 | 字数 | WPS「审阅 → 字数统计」两边各看一次 | 副本字数 = 原稿字数 − 被丢弃块的字数 + 程序生成的标题、目录占位文字、声明页（差几百字以内是正常的；差几千字要查） |
| A5 | 手写编号 | 看图题、表题、公式编号、正文里的「如图2-3所示」 | **和原稿一致，没有被改**（程序只重编标题，并把半角公式编号 `(2-1)` 改成全角）；原稿里的编号本来就跳号、重复的，副本里也一样（P4 的 check 才会报）；写成 `(2.1)` 的公式编号没被改，build 给过警告 |
| A6 | 标题编号 | 看每一章、每一节标题 | 「第1章  绪论」「1.1  研究背景」「1.1.1  …」两个空格；章节顺序和原稿一致；build 警告过的编号差异（比如原稿写「第三章」但它是第 2 章）和正文里的引用对得上吗 |
| A7 | 交叉引用和书签跳转 | 点目录以外的交叉引用、书签 | 跳转还有效（REF 域更新后不出「错误！未找到引用源」） |
| A8 | **标题书签范围** | 对标题（比如原稿目录指向的那几个）插入或更新「REF 标题书签」交叉引用；或在导航里选中标题 | 引用显示的、书签选中的是**完整的新标题，编号在内**（「第1章  绪论」），不是只有「绪论」；原稿里被目录引用的标题书签都还在 |
| A9 | **跨部件批注** | 脚注、尾注里（原稿有的话）和正文里的批注，一条一条对 | 批注窗格里数量、内容和原稿一样；脚注里的批注仍然指在脚注里原来的那句话上；批注、脚注、尾注的编号没有错位，没有「批注丢失锚点」 |

**B. 图片和 MathType**

| # | 项目 | 怎么看 | 预期 |
|---|---|---|---|
| B1 | 图片 | 每张图 | 都在，大小和原稿一样（程序不缩放）；居中；图题在图下方 |
| B2 | 图片太宽 | build 打印过「图片宽 … mm，超过版心」的那几张 | 在 WPS 里手动缩到版心以内；其余的没被切边 |
| B3 | MathType 公式显示 | 每个 MathType 公式 | 都显示，和原稿一样；没有变成空白框或红叉 |
| B4 | **真实 MathType 能否编辑**（单独一项，不和 B3 的「显示」合并） | 双击一个 MathType 公式，改一个字符，确定，再 Ctrl+Z | 能打开 MathType 编辑；打开后公式内容和原稿一样；改完保存重新打开仍然能编辑；本机没装 MathType 就记「未验证」，**不能记成通过** |
| B5 | Word 公式（OMML） | 每个 Word 公式 | 都在，字体 Cambria Math 的显示和原稿一样 |
| B6 | 公式版式 | 单行公式 | 公式居中、编号靠右、**编号是全角括号**「（2-1）」、公式和编号之间没有点线；公式没被截断；行内公式的段落行距不忽大忽小 |
| B7 | 超宽公式 | build 警告过的：OMML 超宽的已改成三列表格；MathType 等公式对象宽度未知 | 表格式的公式居中、编号在右列一行放得下；公式对象有没有超出版心、编号有没有被挤到下一行，逐个看，必要时手动处理 |

**C. 格式是否清理干净**

| # | 项目 | 怎么看 | 预期 |
|---|---|---|---|
| C1 | 字体 | 正文、标题、表格里随便点几处 | 中文宋体/黑体、西文 Times New Roman；没有原稿里的楷体、红色、Arial 残留 |
| C2 | 段落格式 | 正文段落 | 小四、固定行距 20 磅、首行缩进 2 字符、两端对齐；没有原稿的 1.5 倍行距、手动缩进、居中 |
| C3 | 样式窗格 | 打开样式窗格，点几个段落 | 标题是「heading 1/2/3」，正文是「论文正文」，图题「图题」、表题「表题」，参考文献「参考文献条目1/2/3」；没有原稿的自定义样式被正文引用 |
| C4 | 加粗、斜体、下划线、上下标 | 原稿里有这些的地方，**包括靠字符样式（比如「强调」「上标」样式）做出来的** | 都还在，位置一样（x²、H₂O 这类）；原稿里显式取消加粗的地方没有重新变粗 |
| C5 | 旧页眉页脚、旧分节符 | 翻页 | 页眉是「北京印刷学院硕士学位论文」加章名，页脚是页码；没有原稿的页眉页脚文字、没有多余的空白页 |
| C6 | 旧目录、旧封面、旧声明页 | 看前几页和最后一页 | 旧封面、旧目录没有了；目录是更新域后生成的新目录；最后是配置里的声明页 |
| C7 | 表格 | 每张表 | 三线表，没有竖线；合并单元格没乱；表头线在最后一行表头下面；build 警告的「表头按 N 行处理」要看表头线位置对不对；表内字号是五号；列宽、浮动位置和原稿一样 |
| C8 | 表格底纹 | 原稿有灰色表头的表 | 底纹还在（程序不改底纹）；觉得不合适要手动去掉 |
| C9 | 引用上标 | 正文、表格、图题、脚注里各抽 5 处，包括原稿里被拆开的 `[1,2]`、和制表符、脚注标记挨在一起的 | 都是上标；标题里没有引用；参考文献条目前面的 `[n]` 不是上标 |
| C10 | 列表 | 原稿里 Word 自动编号的列表（**包括由段落样式带来编号的**）、手打的 (1)(2) | 自动编号的列表还是自动编号；手打的保持手打；标题的自动编号已被程序生成的编号替代，没有出现双重编号 |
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
| E1 | 标题层级 | 导航窗格（大纲） | 章、节、小节的层级和原稿一样；没有把正文识别成标题（特别是以「数字.数字」开头的短句），也没有漏掉标题 |
| E2 | 低置信度的块 | 步骤 2 里用户确认过的每一个 | 现在的格式符合用户确认的角色 |
| E3 | 摘要、关键词 | 摘要页 | 摘要正文是正文格式，「关键词：」加粗，其余不加粗；ABSTRACT 同理 |
| E4 | 图题、表题 | 每个图题表题 | 都套了图题、表题样式（目录更新后图清单、表清单里有它们）；没有把「图1-1 给出了…」这样的句子当图题 |
| E5 | 结论、致谢、附录 | 这三部分 | 结论是「第N章  结论」；附录是「附录A」一行加标题一行（长标题也是）；致谢是一级标题 |
| E6 | 公式 | 每个公式 | 都被识别成公式（居中靠右编号），没有被当成正文；行内公式没有被当成独立公式 |
| E7 | 没识别到的部分 | analyze 打印的「没有识别到…」 | 要么原稿确实没有，要么是识别漏了（那就要在 structure.json 里改角色） |

**F. 渲染和域（设计 §7、§10 的验收；每一项都要写明用的软件和版本）**

| # | 项目 | 怎么做 | 预期 |
|---|---|---|---|
| F1 | **更新全部域** | 打开副本，Ctrl+A、F9；目录选「更新整个目录」 | 目录、图清单、表清单有内容和页码；没有「错误！」 |
| F2 | **保存后重新打开** | 更新域后保存，关闭，重新打开，再更新一次 | 页眉、页码、目录、节的数量和保存前一样；没有多出空白页 |
| F3 | **导出 PDF** | 导出 PDF，看 PDF | 页眉右侧的章名、页脚页码、公式、图片都在；本机缺宋体、黑体时会换字体，那不是文件的问题 |
| F4 | **章首页标题的位置** | 把各章第一页并排看，量标题离页眉线的距离（设计 §3.3 第 16 条） | 各章一样；不一样的记下哪几章、差多少。LibreOffice 里的位置是**独立的回归基线**，没有做就记「未验证」 |
| F5 | **罗马数字转阿拉伯数字页码** | 看摘要、ABSTRACT、目录、清单页和第 1 章第一页的页脚 | 前面是 I、II、III…，第 1 章第一页是 1，之后连续到声明页 |
| F6 | **TC 目录项（声明页）** | 目录上右键更新整个目录，**做两次**；Alt+F9 看域代码 | 目录域代码是 `TOC \o "1-3" \h \z \u \f`；目录里声明只有一项「独创性声明和学位论文授权使用声明」，页码指向声明页，第二次没有多出重复项；WPS 不认 TC 域时按 P2 清单第 29 项的退路处理 |
| F7 | **跨页表头** | 用一张跨页的长表（没有就在副本里复制行把表撑到跨页，看完不保存） | 第二页顶部重复表头；「续表」两个字用户手动加，程序不管 |
| F8 | **REF 交叉引用跳转** | 原稿里有交叉引用（插入的「图 1」「表 2」）的话，更新域后按住 Ctrl 点它 | 能跳到目标；没有交叉引用就记「无此项」 |
| F9 | 页眉右侧的章名、页码格式 | 逐节看 | 和章标题一致，不带「第N章」；长章名给过警告的要看一行放不放得下 |
| F10 | 声明页 | 最后一页 | 两个声明在同一页，签名处有空白（P2 清单第 23 项） |

- [ ] **Step 5: 记录结果**

请用户逐项回报：**软件和版本、结果（对 / 不对 / 未验证）**。不对的写清楚：项号、现象（截图）、是不是更新域之后才出现。把结果整理成 `docs/reports/p3-manual-check.md`，格式照 P2 的那份，但清单要按项分栏记录软件，缺测的写「未验证」：

```markdown
---
date: 2026-12-XX
status: 已完成 | 有未解决的问题 | 有未验证的项
files: 用户的真实初稿（不提交）、structure.json、排版副本
---

# P3 人工核对清单

## 核对环境

| 软件 | 版本 | 系统 | 用来做了哪些项 |
|---|---|---|---|
| WPS | （填版本） | macOS | A～F |
| Word | 未验证 | | |
| LibreOffice | 未验证 | | |

## 核对结果

| # | WPS（版本、结果） | Word | LibreOffice | 备注（现象、截图位置） |
|---|---|---|---|---|
| A1 | 对 | 未验证 | 未验证 | |
| … | | | | |

- 用什么初稿（几章、有没有图、真实 MathType、表格、脚注、批注），初稿的备份在哪里。
- 每个大项（A～F）整体的结论，不对的逐项列出。
- 没有核对的项和原因（比如没有装 MathType、没有 Word）：写「未验证」，不能写成通过。
- 结论：P3 通过验收 / 哪几项要先修 / 哪几项未验证所以不能算通过。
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
| §6.1 开始前检查 | 修订报错并列出数量（整个包，页眉页脚也算；解析失败也报错）；批注只提示；不能放回去的正文子节点、普通内容控件报错 | 3，4（analyze 先检查），8（build 再检查），9（CLI 打印） |
| §6.1 判断段落类型 | 样式或大纲级别 → 编号写法 → 固定标题名 → 字号加粗（只给低置信度） | 2（模式、读取）、4（规则表） |
| §6.1 旧封面、目录、声明页 | 识别并 `discard`，封面规则可测试（搜索到第一个可信正文标题就停；声明区域在块类型分派前判断） | 4；8（丢弃，重建目录和声明页） |
| §6.1 副本上的修改：删封面目录分节页眉页脚及部件关系 | 丢弃块、清 `sectPr`、删页眉页脚部件和关系 | 4、6、8（`test_cover_old_toc_old_headers…`） |
| §6.1 清段落直接格式、套样式 | 只留样式引用（和列表 `numPr`，含由段落样式带来的列表） | 6、8 |
| §6.1 清 run 格式，留加粗斜体下划线上下标 | `clean_run`（先解析字符样式带来的有效值，保留显式的不加粗） | 6；8（`test_bold_italic_underline…`） |
| §6.1 替换样式表、清主题字体 | `replace_styles`、`fix_numbering` | 6；8（`test_styles_come_from_the_profile…`） |
| §6.1 图片、OMML、OLE、超链接、脚注尾注、批注原地保留，rId 不动 | 元素不复制，只改格式；文字在原范围里改；每个子节点都有去向，每个块恰好输出一次 | 5、7、8（逐处比对关系、字节摘要、公式子树；部件字节不变；恰好一次）；真实 MathType 在 11 |
| §6.1 表格只改边框、对齐、字号 | 三线表、居中、`TableText`，保留合并、浮动定位、底纹、`cantSplit`；表头行数推断时给警告 | 7、8（偏离见「矛盾」第 4 条） |
| §6.1 标题编号去手写、重新生成 | `renumber_heading` | 2、7、8 |
| §6.1 图表公式手写编号保留 | 不重新编号 | 7、8（`duplicate_figure` 问题样本） |
| §6.1 引用改上标，先拼 run，`[1]15-19`，已是上标的保留，标题里报错 | `superscript_citations` | 5、8（重复引用格式用 P2 的 `split_citations`） |
| §6.1 重建分节、页眉页脚、目录域、图表清单、声明页 | P2 的 `layout/` | 8 |
| §6.1 声明页：已有的丢弃，用 profile 的替换 | 旧声明页规则、`add_declaration` | 4、8 |
| §7 公式（居中、编号右对齐、单倍行距；超宽改三列表格） | `ThesisEquation` 样式的两个制表位；全角括号；确认结构后才重排；OMML 超宽改三列表格；MathType 宽度未知给「需人工核对」 | 7、8、11；公式对象见「矛盾」第 5 条 |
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
| §2 原文件永远不改 | `refuse_overwrite`；先写临时文件，自检和包检查通过后原子替换，失败时旧输出不动 | 8、9 |
| §10 测试样本：合规 | 手打编号、混用样式、直接格式、1.5 倍行距、主题字体、批注、多行表头和合并单元格、OMML、图片、超链接、脚注 | 1 |
| §10 测试样本：问题 | 引用在标题里、修订、图表编号重复（其余 7 种见 Task 1 的表）。「文献首次引用跳号」「图前面没有提示」报的是 check 的内容，样本留给 P4 | 1、8 |
| §10 端到端 | 图片、超链接、脚注、批注的关系有效（逐处比对），格式标记完好，正文逐段一致（`docx_audit`）；问题样本的完整警告列表和预期逐条相同 | 8、10 |
| §10 真实 MathType 样本、人工验收 | 代码造不出来；Word、WPS 更新全部域、保存重开、导出 PDF、章首页标题位置、页码格式转换、TC 目录项、跨页表头、REF 跳转，按软件分栏记录，缺测写「未验证」 | 11（人工） |
| §12 清理时误删有语义的格式 | 只清 §6.1 列的格式；字符样式带来的加粗斜体上下标先写成直接格式；测试里放加粗、斜体、上下标、OLE 对象、文本框 | 6、8 |
| §12 文本框里的文字没套格式 | 提示和警告，文字不动 | 3、4、8 |
| §12 残留的自定义样式 | 保留但正文不再引用，去主题字体 | 6 |
| §8 完整 check、§9 SKILL.md、§11 仓库边界 | P4 | 不在 P3 |

## 自查

- **覆盖**：上表每一行都有对应的任务。没做完的只有：宽度未知的公式对象（MathType）不能改三列表格（只给「需人工核对」的警告，见「矛盾」第 5 条）、「续表」（设计文档本来就写了用户手动）、渲染验收（本机没有 Word、LibreOffice，放在 Task 11，缺测记「未验证」）。
- **占位符**：计划里没有 TBD、TODO、「以后补」。每个代码步骤都是完整的文件内容，每条命令都写了预期。
- **类型和名字一致**：
  - `Item(index, element, role, markers)`、`_Unit(key, lead, items)`、`_Part(group, header, emit)` 只在 `from_docx.py` 里定义和使用；`DocxBuildResult(BuildResult)` 加一个 `written`；
  - `StyleMap(ids, names, final_ids, generated_ids, effects, numbering)` 在 `docx_clean.py` 定义，`docx_blocks.py` 和 `from_docx.py` 用它，测试里用 `StyleMap(final_ids=set())` 或带 `ids`、`names`、`effects` 的实例；
  - `DocxAnalysis(structure, notices)`、`Classified(role, confidence)`、`headings_without_parent(roles)` 在 `docx_analyzer.py`；
  - `open_docx`、`preflight(doc) -> list[str]`、`check_body`、`InvalidDocxError`、`RevisionError`、`UnsupportedDocxError`、`find_textboxes(doc) -> list[int]`、`count_revisions`、`count_comments` 在 `docx_preflight.py`；
  - `segments(p)`、`style_range(p, 段号, lo, hi, apply)`、`replace_text`、`delete_range`、`set_bold` 在 `docx_text.py`；
  - `equation_parts(p) -> EquationParts | None`、`number_text(number) -> (text, warning)`、`layout_equation(...) -> list[str]`、`wide_equation_table(...)`、`restyle_equation_table(...) -> list[str]`、`restyle_table(...) -> int`、`marked_header_rows`、`header_row_count`、`format_reference(...) -> int`、`renumber_heading(...) -> (编号, 文字)`、`split_appendix_title(p) -> (字母, 标题)` 在 `docx_blocks.py`；
  - `build_from_docx(structure_path, profile, output, lists=None, partial=False) -> DocxBuildResult`、`audit(structure_path, output, profile, lists=None) -> list[str]`；
  - 测试 fixture：`png`、`make_draft`、`run_source`、`run_draft`、`analyzed_draft`、`built_draft`、`wml_schema`，在 `conftest.py` 里定义，测试文件里的用法和定义一致；`confirm(structure_path, {文字: 角色})` 断言需要确认的块恰好就是列出的。
  - 测试里用到的 `docx_samples` 名字：`make_compliant_draft`、`PROBLEMS`、`append_xml`、`edit_part`、`para`、`run`、`tab`、`omath`、`NS`、`_SDT`、`_TEXTBOX`、`_fresh_document`。
- **和前面任务的依赖**：每个任务的测试只用前面任务里已经存在的模块（`conftest.py` 里引用 analyze、build 的地方都在函数里才导入；`test_samples.py` 不依赖 `verify_package`，那条检查放在 `test_package.py`）。这一点已经在重放里验证：每个任务的「确认失败」一步，失败的原因都是缺少这个任务要写的模块。

## 重放记录

重放的起点是干净克隆（P2 的 `src/`、`tests/` 没有变化）上的 `uv sync`，脚本从这份计划的文本里取出 27 个带 `path=` 的代码块（27 个不同的文件），按任务顺序写入，并运行了 36 条命令（其中 9 条是提交）。结果：

| 任务 | 「确认失败」一步 | 「确认通过」一步 |
|---|---|---|
| 1 样本和 fixture | 收集阶段 1 个错误（找不到 `docx_samples`） | `24 passed, 5 skipped`；带 XSD `29 passed` |
| 2 读取工具和文字模式 | 1 个错误（`docx_patterns` 导入不了） | `23 passed` |
| 3 开始前的检查 | 1 个错误 | `36 passed, 1 skipped`；带 XSD `37 passed` |
| 4 analyze | 1 个错误 | `39 passed` |
| 5 改文字和引用上标 | 1 个错误 | `28 passed` |
| 6 样式表、清格式、包 | 2 个错误 | `23 passed` |
| 7 块的排版 | 1 个错误（`docx_blocks` 导入不了） | `37 passed` |
| 8 build 和对账 | 3 个错误 | `73 passed, 4 skipped`；带 XSD `55 passed`；`tests/word_draft` 全部 `283 passed, 10 skipped` |
| 9 命令行 | `9 failed, 8 passed` | `22 passed` |
| 10 收尾验证 | | 全量 `762 passed, 11 skipped`；带 XSD `773 passed`；命令行走一遍（含对账命令退出码 0）的输出和「预期」一致；`git status --short` 为空 |

重放结束后，克隆里的 `src/`、`tests/` 和写计划时跑通的那份逐文件比对，没有任何差异。Task 11 是人工检查点，没有重放。
