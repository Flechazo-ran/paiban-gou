# P4：完整检查、SKILL.md、CI 和发布准备 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 做出完整的 `thesis-format check`（格式、引用、编号、占位、声明页、环境）和 `thesis-format format`，写好给 agent 用的 `skill/SKILL.md`，配好 GitHub Actions（测试矩阵、schema 校验、LibreOffice 渲染测试），补齐发布需要的文件，最后停在人工检查点，不推送。

**Architecture:** `check` 是一个新包 `thesis_format/check/`：`context.py` 把任意 docx 读成带角色、章名、分节的块（角色优先用对得上的 `structure.json`，否则复用 `analyze_docx`），`resolve.py` 解析实际生效的格式，每类规则一个文件，都只往 `report.py` 的 `Report` 里加 `Finding`，`runner.py` 把它们串起来。能复用的都复用：`analyze` 的分类和正则、`docx_blocks.header_row_count`、`docx_renumber.REF_RE` 和 `normalize_label`、`layout/citations.CITATION_RE`、`placeholders.PLACEHOLDERS`、`profile` 的全部配置。渲染测试放在 `tests/render/`，用 `render` 标记在本机默认不跑。

**Tech Stack:** Python 3.10+、python-docx、lxml、pydantic、pytest、uv、PyMuPDF（只用于测试）、LibreOffice 24.2（只在 CI 里）、GitHub Actions。

---

## 范围

P1～P3 在 main 上已经完成（写这份计划时 main 是 3227edc，其中包含对 `docx_renumber._field_names` 的一处修复）：项目骨架、LaTeX 转 OMML、Markdown 路径、Word 初稿路径，949 个测试。这份计划是最后一份，对应设计文档 §8（检查）、§9（Agent 工作流程）、§10（渲染测试和 CI）、§11（仓库边界）、§13（版本）。

| 任务 | 做什么 |
|---|---|
| 1 | `Finding`、`Report`、三级 Markdown 报告 |
| 2 | 实际生效的格式：直接格式、字符样式、段落样式（`basedOn` 链）、表格样式、`docDefaults`、主题字体 |
| 3 | 文档视图：每块的角色、章名、分节、位置；角色来源（`structure.json` 或自动识别） |
| 4 | 段落和文字的格式检查 |
| 5 | 三线表、页面设置、页眉页脚页码 |
| 6 | 引用检查 |
| 7 | 图、表、公式编号检查 |
| 8 | 残留占位、声明页原文、本机字体、需人工核对 |
| 9 | `run_check` 和 `thesis-format check` |
| 10 | 端到端验收：build 的结果零错误；问题样本只报指定的几条 |
| 11 | `thesis-format format` |
| 12 | 仓库边界测试、LICENSE、打包元数据、把 `schools/` 装进 wheel |
| 13 | `skill/SKILL.md` 和 `skill/agents/openai.yaml` |
| 14 | GitHub Actions：测试矩阵、schema 校验、渲染 job；XSD 下载脚本 |
| 15 | 渲染测试：PDF 读取函数（本机可测）、UNO 转换脚本、冒烟测试、版式断言（只能在 CI 上跑） |
| 16 | 新学校的验收测试、README、CONTRIBUTING |
| 17 | 最终验证、用真实初稿跑 `check`、人工检查点 |

## 这份计划验证过什么，没验证什么

**验证过的：** 计划作者在临时克隆（从 main 3227edc 克隆，`uv sync`）里，把本计划里每个「写入」「追加」「替换」块和每条 Run 命令按顺序执行了一遍：写测试、确认测试失败、写实现、确认通过、提交。文件内容就是计划里的代码块（用脚本从计划里提取，没有重新敲）。最后从干净克隆完整重放了一次，全部通过。重放后 `uv run pytest -q` 是 1105 passed、16 skipped、14 deselected；设了 `OOXML_XSD_DIR` 时 1121 passed（没有 skipped）（deselected 是 `render` 标记的测试，本机默认不选；skipped 是 P2、P3 就有的 schema 测试，设了 `OOXML_XSD_DIR` 就不 skip）。Python 3.10 和 3.13 各跑了全量测试，通过。

**审核后的改动（2026-12-07，对照审核记录）：** 解析器不再把缺省字号当 10 磅，加粗、斜体按切换属性处理，主题字体用真实的 theme XML 加 `w:lang` 解析并有测试（Task 2）；格式检查补了下划线、颜色、荧光笔、底纹、删除线、字符样式，符号表标题也检查（Task 4）；表格遇到条件样式只把受影响的属性标成未判定，直接写的边框照常检查（Task 2、5）；页眉检查补了右侧文字、下边框、右对齐制表位、每节自己的页眉、分节符类型（Task 5）；脚注被多处引用时只扫一次，全角连字符的引用范围有测试（Task 6）；问题样本逐条断言级别、code、位置和完整消息（Task 10）；声明页只比声明片段那么多段，多出来的段落单独给警告（Task 8）；CI 改成 `uv sync --locked`、action 锁定到提交 SHA、公式字体映射到 Latin Modern Math、写明 `render` 在去掉 `continue-on-error` 之前不是发布门禁（Task 14）；首次 CI 冒烟是硬门槛，真实初稿的步骤只在文件存在时执行，声明页方案 B 之后要重跑相关测试、打包测试和全量测试（Task 15、17）；打包测试在没有网络时跳过并说明原因，新学校的验收测试先检查配置兼容（Task 12、16）；`basedOn` 有环标未判定，罗马数字严格校验，`convert_plain` 用独立的临时 profile，`fetch_xsd.py` 按文件名找成员并校验必需的 XSD（Task 2、14、15）。上一版重放里 P3 的那条偶发失败（`test_a_cross_reference_field_is_not_changed_and_is_warned`）是 `docx_renumber._field_names` 用 `id()` 做 key 引起的，main 上的 3227edc 已经修了，这一版是基于它重放的。

**没法在本机验证的（标「CI 首次运行时核实」）：**

| 部分 | 为什么没法验证 | 怎么降低风险 |
|---|---|---|
| `ci/docx_to_pdf_uno.py` | 本机没有 LibreOffice 和 `uno` 模块，只做了语法检查 | API 名按 LibreOffice 的 API 文档核实；`render-smoke` 里有一条测试专门验证它能更新目录；它失败时先看这里 |
| `tests/render/test_render_smoke.py`、`test_render_layout.py` | 同上，本机 `-m render` 全部 skip，只证明导入和 fixture 没错 | 冒烟和版式分成两个 job：`render-smoke` 必须绿，`render` 允许失败，第一次运行后对着 PDF 核对每条断言再去掉 `continue-on-error` |
| `ci/fonts.conf` 对 LibreOffice 是否生效 | fontconfig 的语法在本机用 fontconfig 2.17 加解压的 Noto 字体验证过（`fc-match` 输出符合预期）；LibreOffice 是否采用，没法验证 | `test_markdown_fonts_are_the_mapped_open_fonts` 断言 PDF 里嵌入的字体名 |
| 工作流里 action 的行为 | `actionlint` 1.7.12 只检查语法和表达式；各 action 的 tag 用 GitHub API 查过存在 | 第一次推送后看日志 |
| 三线表线宽在 PDF 里怎么表示、页脚页码读不读得出 | 没有真实的 LibreOffice 输出 | `pdf_helpers.py` 两种线都认；页脚按文字读（LibreOffice 不写 `/PageLabels`，是读源码得到的结论） |

**LibreOffice 的结果只是回归基线，不能代替 Word 和 WPS 的人工验收**：排版引擎不同，字体是开源字体。这一点写在 README 的「已知限制」和 Task 15 里。

## 与设计文档的出入（不改设计文档，记在这里）

1. **§8「有确认过的 structure.json 就用它」只在检查原稿本身时成立。** `structure.json` 的 `index` 对应的是 analyze 时的那个文件；build 生成的文件块数、顺序都不同，对不上。所以 `check` 只有在 `structure.json` 的 sha256 和被检查的文件一致、块数相同时才用它，否则警告并改用自动识别。自动识别对 build 的输出效果很好（示例论文 94 块全部高置信度）。
2. **§10「合规样本经过 analyze、build、check 要求零错误」：P3 的合规样本做不到。** 它为了测试 build 而写，内容上引用了 [1]～[6] 但只列了 3 条参考文献，还有一句以「表A-1」开头却没有这张表的话。Task 10 在样本的副本上把这几处改对再测，不改 P3 的样本和测试。
3. **§4 的仓库结构写的是 `checker/`，实际包名是 `check/`**（和 `analyze/`、`build/` 的命名一致）。
4. **§10「页码格式（罗马数字转阿拉伯数字）」**：LibreOffice 的 PDF 不写页码标签，所以从页脚文字读，再把罗马数字转成数字。
5. **§8 的格式比较覆盖 profile 里有的属性和设计第 35 条要求清掉的格式**：对齐、行距、段前段后、缩进、中西文字体、字号、加粗、整段斜体、三线表的线、页面设置、页眉（文字、下边框、制表位、每节自己的页眉）、页码域和格式，以及下划线、颜色、荧光笔、底纹、删除线、字符样式（脚注引用和超链接这两个程序自己用的字符样式除外）。程序自己写的红字不报格式错误：占位文字（C00000）由占位检查报错，转不了的 LaTeX 公式（FF0000，以 `$` 开头）列进「需人工核对」。
5a. **解析不了的不猜**：缺省字号、两层以上样式同时设了加粗或斜体、没有 `w:lang` 又没有 `ea` 字体名的主题字体、条件表格样式设的那几个属性、`basedOn` 有环，都标「未判定」。Word 在没有任何字号时用 10 磅、切换属性的异或细节，计划作者没有在规范原文里核实，所以走「未判定」。
6. **P1～P3 留下的两个打包问题**在 Task 12、14 里修了：wheel 里没有 `schools/`（`pip install` 之后 `--school bigc` 会找不到配置）；`.gitignore` 里写 `build/` 会让 hatchling 把 `src/thesis_format/build/` 一起排除（测试抓到过，所以写成 `/build/`）。
7. **§11「声明页原文能不能公开，要用户决定」**：做不了决定，Task 17 的检查点里给了两种做法，B 做法在临时克隆里试过。

## 文件结构

新建：

- `src/thesis_format/check/`：`__init__.py`、`report.py`、`resolve.py`、`context.py`、`rules_format.py`、`rules_tables.py`、`rules_page.py`、`rules_citations.py`、`rules_numbering.py`、`rules_misc.py`、`runner.py`
- `skill/SKILL.md`、`skill/agents/openai.yaml`
- `.github/workflows/ci.yml`、`ci/fonts.conf`、`ci/docx_to_pdf_uno.py`、`scripts/fetch_xsd.py`
- `LICENSE`、`README.md`、`CONTRIBUTING.md`
- `tests/check/`：`conftest.py`、`check_helpers.py`、`test_report.py`、`test_resolve.py`、`test_context.py`、`test_rules_format.py`、`test_rules_tables.py`、`test_rules_page.py`、`test_rules_citations.py`、`test_rules_numbering.py`、`test_rules_misc.py`、`test_cli_check.py`、`test_e2e_markdown.py`
- `tests/word_draft/`：`clean_draft.py`、`test_check_e2e.py`、`test_format_command.py`
- `tests/render/`：`pdf_helpers.py`、`lo_convert.py`、`conftest.py`、`test_pdf_helpers.py`、`test_render_smoke.py`、`test_render_layout.py`
- `tests/`：`test_cli_format.py`、`test_repo_boundary.py`、`test_packaging.py`、`test_skill.py`、`test_ci_workflow.py`、`test_school_profiles.py`、`test_docs.py`

修改：`src/thesis_format/cli.py`（`check`、`format`）、`src/thesis_format/layout/citations.py`（两个公开函数）、`pyproject.toml`、`.gitignore`、`tests/conftest.py`、`tests/word_draft/conftest.py`。

## 约定

- 提交信息英文，Conventional Commits，结尾 `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`（执行者换成自己的署名）。
- 每个任务结束提交一次。**不推送，不创建 GitHub 仓库。**
- 命令都在仓库根目录运行，用 `uv run`。
- 代码注释用英文，报告和错误信息用中文（和 P1～P3 一致）。

---

### Task 1: 检查结果的数据结构和 Markdown 报告

**Files:**
- Create: `src/thesis_format/check/__init__.py`
- Create: `src/thesis_format/check/report.py`
- Test: `tests/check/test_report.py`

`Finding` 是一条检查结果，`Report` 收集它们并输出三级 Markdown。后面所有规则都只做一件事：往 `Report` 里加 `Finding`。同一类问题的 `message` 文字必须完全相同，报告才会把它们合并成一条并列出所有位置。

- [ ] **Step 1: 写失败的测试**

写入 `tests/check/test_report.py`：

```python
from thesis_format.check.report import ERROR, MANUAL, MAX_PLACES, WARNING, Report


def make() -> Report:
    return Report(source="a.docx", school="bigc", roles_from="自动识别")


def test_counts_and_codes():
    report = make()
    report.add(ERROR, "format.size", "正文字号是五号，应为小四", "第 3 块")
    report.add(WARNING, "format.italic", "整段是斜体", "第 4 块")
    report.add(MANUAL, "manual.terms", "术语是否统一")
    assert report.errors == 1
    assert report.codes() == ["format.size"]
    assert report.codes(WARNING) == ["format.italic"]
    assert report.summary() == "错误 1 条，警告 1 条，需人工核对 1 条"


def test_markdown_groups_equal_findings():
    report = make()
    for n in (3, 5, 8):
        report.add(ERROR, "format.size", "正文字号是五号，应为小四", f"第 {n} 块")
    text = report.markdown()
    assert "## 错误（3）" in text
    assert text.count("正文字号是五号，应为小四") == 1
    assert "（3 处）：第 3 块；第 5 块；第 8 块" in text


def test_markdown_names_only_the_first_places():
    report = make()
    for n in range(1, MAX_PLACES + 5):
        report.add(ERROR, "format.size", "字号不对", f"第 {n} 块")
    text = report.markdown()
    assert f"第 {MAX_PLACES} 块 等" in text
    assert f"第 {MAX_PLACES + 1} 块" not in text


def test_empty_levels_say_none():
    assert make().markdown().count("（无）") == 3


def test_header_lines_and_undetermined_section():
    report = make()
    report.mark_undetermined("缩进")
    report.mark_undetermined("缩进")
    text = report.markdown()
    assert "- 文件：a.docx" in text
    assert "- 段落角色来源：自动识别" in text
    assert "## 未判定的属性" in text
    assert "- 缩进：2 处" in text
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/check/test_report.py -q`
Expected: FAIL，报 `ModuleNotFoundError: No module named 'thesis_format.check'`

- [ ] **Step 3: 写实现**

写入 `src/thesis_format/check/__init__.py`：

```python
"""The ``check`` command: format, citation and numbering checks of any .docx (spec section 8)."""
```

写入 `src/thesis_format/check/report.py`：

```python
"""Findings of the check command and their Markdown report."""
from __future__ import annotations

from dataclasses import dataclass, field

ERROR, WARNING, MANUAL = "error", "warning", "manual"
TITLES = {ERROR: "错误", WARNING: "警告", MANUAL: "需人工核对"}
MAX_PLACES = 8  # places named under one grouped finding


@dataclass(frozen=True)
class Finding:
    severity: str
    code: str  # "format.size", "citation.uncited" ...
    message: str  # the same text for the same problem, so that equal problems group
    where: str = ""  # "第 12 块「近年来…」（第1章 引言）"


@dataclass
class Report:
    source: str
    school: str
    roles_from: str = ""
    findings: list[Finding] = field(default_factory=list)
    #: property -> number of places it could not be read for (shown, never counted as an error)
    undetermined: dict[str, int] = field(default_factory=dict)

    def add(self, severity: str, code: str, message: str, where: str = "") -> None:
        self.findings.append(Finding(severity, code, message, where))

    def of(self, severity: str) -> list[Finding]:
        return [f for f in self.findings if f.severity == severity]

    def codes(self, severity: str = ERROR) -> list[str]:
        """The codes of the findings of one level, one entry per finding (a code can repeat)."""
        return [f.code for f in self.of(severity)]

    @property
    def errors(self) -> int:
        return len(self.of(ERROR))

    def mark_undetermined(self, prop: str) -> None:
        self.undetermined[prop] = self.undetermined.get(prop, 0) + 1

    def summary(self) -> str:
        counts = [len(self.of(s)) for s in (ERROR, WARNING, MANUAL)]
        return f"错误 {counts[0]} 条，警告 {counts[1]} 条，需人工核对 {counts[2]} 条"

    def markdown(self) -> str:
        lines = ["# 格式检查报告", "", f"- 文件：{self.source}", f"- 学校：{self.school}"]
        if self.roles_from:
            lines.append(f"- 段落角色来源：{self.roles_from}")
        lines += [f"- 结果：{self.summary()}", ""]
        for severity in (ERROR, WARNING, MANUAL):
            found = self.of(severity)
            lines += [f"## {TITLES[severity]}（{len(found)}）", ""]
            lines += _group_lines(found) or ["（无）"]
            lines.append("")
        if self.undetermined:
            lines += ["## 未判定的属性", "",
                      "下面这些属性程序读不出来（比如表格条件样式、自动编号带来的缩进），没有当作错误：", ""]
            lines += [f"- {prop}：{n} 处" for prop, n in sorted(self.undetermined.items())]
            lines.append("")
        return "\n".join(lines)


def _group_lines(findings: list[Finding]) -> list[str]:
    """One bullet per distinct problem, in order of first appearance, with every place it happens."""
    groups: dict[tuple[str, str], list[str]] = {}
    for f in findings:
        places = groups.setdefault((f.code, f.message), [])
        if f.where:
            places.append(f.where)
    lines = []
    for (_, message), places in groups.items():
        if not places:
            lines.append(f"- {message}")
            continue
        shown = "；".join(places[:MAX_PLACES]) + (" 等" if len(places) > MAX_PLACES else "")
        lines.append(f"- {message}（{len(places)} 处）：{shown}")
    return lines
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/check/test_report.py -q`
Expected: PASS，输出含 `5 passed`

- [ ] **Step 5: 提交**

提交：

```bash
git add src/thesis_format/check tests/check
git commit -q -m "feat(check): findings and the three-level Markdown report" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```
### Task 2: 实际生效的格式（样式解析器）

**Files:**
- Create: `src/thesis_format/check/resolve.py`
- Test: `tests/check/conftest.py`
- Test: `tests/check/test_resolve.py`

规则：直接格式 → 字符样式 → 段落样式（沿 `basedOn` 链）→ 表格样式 → `docDefaults`，每个属性单独合并，高优先级只盖住它自己设了的属性。解析不了的属性不猜，记进 `unresolved`，调用方标「未判定」：

- **字号**：样式链、`docDefaults` 里都没有 `w:sz` 时，`size_pt` 是 `None`、标「size」未判定。（Word 在这种情况下用 10 磅，但计划作者没有在规范原文里核实这一条，所以不把 10 磅当作已知值；build 生成的文档总有 `docDefaults` 字号，不受影响。）
- **加粗、斜体、删除线（切换属性）**：ECMA-376 17.7.3 规定这类属性在「表格样式、段落样式、字符样式」几层之间是切换（异或）的，同一类样式沿 `basedOn` 链则是最近的一层说了算。直接格式总是绝对值。实现：直接格式有就用它；否则收集 `docDefaults`、表格样式链、段落样式链、字符样式链各自「最近一层」的值，只有一层说了话，或者几层说的全是「关」，结果就确定；其余情况（两层以上，其中有「开」）是真正的切换，异或的细节没有在规范原文里逐条核实，标「bold」「italic」「strike」未判定，不猜。
- **主题字体**：`asciiTheme`、`hAnsiTheme` 取主题部件里对应的 `latin` 字体；`eastAsiaTheme` 先取主题里 `ea` 的字体名，空的话按 `w:lang` 的 `eastAsia` 属性（`zh-CN` 对应 `Hans`，`zh-TW`、`zh-HK` 对应 `Hant`，`ja-JP` 对应 `Jpan`，`ko-KR` 对应 `Hang`）取 `<a:font script="…">`；**没有 `w:lang` 且 `ea` 是空的，就取不到，标未判定，不猜**。
- **表格条件样式（`w:tblStylePr`）**：只把条件样式里写了的那几个属性标成未判定（比如它写了 `w:b`，只有「加粗」未判定），并且段落样式、字符样式、直接格式里写了的属性不受影响（它们优先级更高）。
- 来自自动编号的缩进、以「行」为单位的段前段后、`basedOn` 有环：标未判定。

- [ ] **Step 1: 写测试用的构造函数和失败的测试**

写入 `tests/check/conftest.py`：

```python
import pytest
from docx.oxml import parse_xml

from thesis_format.layout.package import new_document

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


@pytest.fixture()
def doc_with():
    """``doc_with(styles_xml, body_xml)``: a blank document with exactly these styles and body children."""

    def make(styles_xml: str, body_xml: str):
        doc = new_document()
        styles = doc.styles.element
        for child in list(styles):
            styles.remove(child)
        for node in list(parse_xml(f"<w:styles {NS}>{styles_xml}</w:styles>")):
            styles.append(node)
        anchor = doc.element.body[-1]  # the section properties
        for node in list(parse_xml(f"<w:body {NS}>{body_xml}</w:body>")):
            anchor.addprevious(node)
        return doc

    return make
```

写入 `tests/check/test_resolve.py`：

```python
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part

from thesis_format.analyze.docx_reader import W, body_blocks
from thesis_format.check.resolve import Resolver, parse_theme

STYLES = """
<w:docDefaults>
  <w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体"/><w:sz w:val="21"/></w:rPr></w:rPrDefault>
  <w:pPrDefault><w:pPr><w:spacing w:before="100"/></w:pPr></w:pPrDefault>
</w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="A"><w:name w:val="A"/><w:basedOn w:val="Normal"/>
  <w:pPr><w:jc w:val="center"/><w:ind w:firstLine="480" w:firstLineChars="200"/></w:pPr>
  <w:rPr><w:rFonts w:eastAsia="黑体" w:ascii="Arial"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="B"><w:name w:val="B"/><w:basedOn w:val="A"/>
  <w:pPr><w:spacing w:after="200"/><w:ind w:hanging="360"/></w:pPr></w:style>
<w:style w:type="character" w:styleId="Big"><w:name w:val="Big"/><w:rPr><w:sz w:val="24"/><w:b/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Numbered"><w:name w:val="Numbered"/><w:pPr><w:numPr><w:numId w:val="3"/></w:numPr></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="BoldPara"><w:name w:val="BoldPara"/><w:rPr><w:b/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="BoldBase"><w:name w:val="BoldBase"/><w:rPr><w:b/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="UnboldChild"><w:name w:val="UnboldChild"/><w:basedOn w:val="BoldBase"/><w:rPr><w:b w:val="0"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Unbold"><w:name w:val="Unbold"/><w:rPr><w:b w:val="0"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Loop1"><w:name w:val="Loop1"/><w:basedOn w:val="Loop2"/></w:style>
<w:style w:type="paragraph" w:styleId="Loop2"><w:name w:val="Loop2"/><w:basedOn w:val="Loop1"/></w:style>
<w:style w:type="table" w:styleId="Fancy"><w:name w:val="Fancy"/>
  <w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="right"/></w:pPr><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>
"""

#: the fonts part of an Office theme, as Word writes it (the East Asian typeface is empty, scripts are listed)
THEME = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements>
<a:fontScheme name="Office">
<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/>
<a:font script="Hans" typeface="等线 Light"/><a:font script="Jpan" typeface="游ゴシック Light"/></a:majorFont>
<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>
<a:font script="Hans" typeface="等线"/><a:font script="Hant" typeface="新細明體"/><a:font script="Jpan" typeface="游明朝"/></a:minorFont>
</a:fontScheme></a:themeElements></a:theme>""".encode("utf-8")


def first(doc, tag="p"):
    return next(b for b in body_blocks(doc) if b.tag == W + tag)


def run_of(doc_with, body, styles=STYLES, **kwargs):
    """The format of the first run of the first paragraph of ``body``."""
    doc = doc_with(styles, body)
    p = first(doc)
    return Resolver(doc, **kwargs).run_format(p.find(W + "r"), p)


def test_paragraph_properties_merge_one_attribute_at_a_time(doc_with):
    body = '<w:p><w:pPr><w:pStyle w:val="B"/><w:spacing w:line="400" w:lineRule="exact"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'
    doc = doc_with(STYLES, body)
    fmt = Resolver(doc).paragraph_format(first(doc))
    assert fmt.align == "center"  # from A, two levels down
    assert (fmt.before_pt, fmt.after_pt) == (5.0, 10.0)  # before from docDefaults, after from B
    assert (fmt.line_rule, fmt.line) == ("exact", 400)  # direct
    assert fmt.first_chars is None  # B's hanging indent replaced A's first-line indent, characters included
    assert fmt.first_pt == -18.0


def test_default_paragraph_style_applies_without_pstyle(doc_with):
    doc = doc_with(STYLES, "<w:p><w:r><w:t>x</w:t></w:r></w:p>")
    fmt = Resolver(doc).paragraph_format(first(doc))
    assert fmt.align == "left"
    assert (fmt.line_rule, fmt.line) == ("auto", 240)


def test_run_fonts_size_and_bold_come_from_every_level(doc_with):
    body = ('<w:p><w:pPr><w:pStyle w:val="A"/></w:pPr><w:r><w:rPr><w:rStyle w:val="Big"/>'
            '<w:rFonts w:eastAsia="楷体"/></w:rPr><w:t>x</w:t></w:r></w:p>')
    fmt = run_of(doc_with, body)
    assert fmt.east_asia == "楷体"  # direct
    assert fmt.ascii == "Arial"  # paragraph style A
    assert fmt.size_pt == 12.0 and fmt.bold is True  # character style Big; only one level says bold
    assert fmt.italic is False and not fmt.superscript and fmt.char_style == "Big"


def test_size_comes_from_doc_defaults_and_is_unresolved_when_nothing_sets_it(doc_with):
    assert run_of(doc_with, "<w:p><w:r><w:t>x</w:t></w:r></w:p>").size_pt == 10.5
    bare = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    fmt = run_of(doc_with, "<w:p><w:r><w:t>x</w:t></w:r></w:p>", styles=bare)
    assert fmt.size_pt is None and "size" in fmt.unresolved
```

追加到 `tests/check/test_resolve.py` 末尾：

```python


def theme_blob(ea_minor: str = "") -> bytes:
    return THEME.replace('<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/>'.encode(),
                         f'<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="{ea_minor}"/>'.encode())


EA_RUN = ('<w:p><w:r><w:rPr><w:rFonts w:eastAsiaTheme="minorEastAsia" w:asciiTheme="minorHAnsi" w:ascii="Arial"/>{lang}'
          '</w:rPr><w:t>x</w:t></w:r></w:p>')


def test_parse_theme_reads_the_font_scheme():
    theme = parse_theme(THEME)
    assert (theme["minorHAnsi"], theme["minorEastAsia"], theme["minor:Hans"]) == ("Calibri", "", "等线")
    assert (theme["majorAscii"], theme["minor:Jpan"], theme["minor:Hant"]) == ("Calibri Light", "游明朝", "新細明體")


def test_theme_fonts_follow_the_language_of_the_run(doc_with):
    theme = parse_theme(THEME)
    zh = run_of(doc_with, EA_RUN.format(lang='<w:lang w:eastAsia="zh-CN"/>'), theme=theme)
    assert (zh.east_asia, zh.ascii) == ("等线", "Calibri")  # a theme name beats the explicit Arial of the same element
    for lang, expected in (("zh-TW", "新細明體"), ("ja-JP", "游明朝")):
        assert run_of(doc_with, EA_RUN.format(lang=f'<w:lang w:eastAsia="{lang}"/>'), theme=theme).east_asia == expected


def test_without_a_language_an_empty_east_asian_theme_font_is_not_guessed(doc_with):
    fmt = run_of(doc_with, EA_RUN.format(lang=""), theme=parse_theme(THEME))
    assert fmt.east_asia is None and "font" in fmt.unresolved
    named = run_of(doc_with, EA_RUN.format(lang=""), theme=parse_theme(theme_blob("宋体")))  # the theme names the typeface itself
    assert named.east_asia == "宋体" and "font" not in named.unresolved


def test_the_theme_part_of_the_document_is_read(doc_with):
    doc = doc_with(STYLES, EA_RUN.format(lang='<w:lang w:eastAsia="zh-CN"/>'))
    doc.part.relate_to(Part(PackURI("/word/theme/theme1.xml"), CT.OFC_THEME, THEME, doc.part.package), RT.THEME)
    p = first(doc)
    assert Resolver(doc).run_format(p.find(W + "r"), p).east_asia == "等线"


def test_indent_from_numbering_is_unresolved_unless_set_directly(doc_with):
    body = ('<w:p><w:pPr><w:pStyle w:val="Numbered"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="Numbered"/><w:ind w:left="0"/></w:pPr><w:r><w:t>y</w:t></w:r></w:p>')
    doc = doc_with(STYLES, body)
    one, two = body_blocks(doc)
    resolver = Resolver(doc)
    assert "indent" in resolver.paragraph_format(one).unresolved
    assert "indent" not in resolver.paragraph_format(two).unresolved


TABLE = '<w:tbl><w:tblPr><w:tblStyle w:val="Fancy"/></w:tblPr><w:tr><w:tc>{p}</w:tc></w:tr></w:tbl>'


def test_a_conditional_table_style_only_makes_the_properties_it_sets_unresolved(doc_with):
    doc = doc_with(STYLES, TABLE.format(p="<w:p><w:r><w:t>x</w:t></w:r></w:p>"))
    p = next(first(doc, "tbl").iter(W + "p"))
    resolver = Resolver(doc)
    assert resolver.paragraph_format(p).unresolved == {"align"}  # the style sets jc and bold, nothing else
    run = resolver.run_format(p.find(W + "r"), p)
    assert run.unresolved == {"bold"} and run.bold is None and run.size_pt == 10.5


def test_direct_formatting_beats_the_conditional_style(doc_with):
    cell = '<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>x</w:t></w:r></w:p>'
    doc = doc_with(STYLES, TABLE.format(p=cell))
    p = next(first(doc, "tbl").iter(W + "p"))
    resolver = Resolver(doc)
    run = resolver.run_format(p.find(W + "r"), p)
    assert resolver.paragraph_format(p).unresolved == set() and run.unresolved == set() and run.bold is False


def test_bold_toggles_between_style_types_but_not_along_a_basedon_chain(doc_with):
    def bold(style, run_props=""):
        body = f'<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr><w:r><w:rPr>{run_props}</w:rPr><w:t>x</w:t></w:r></w:p>'
        return run_of(doc_with, body)

    assert bold("BoldPara").bold is True  # one level says bold
    assert bold("UnboldChild").bold is False  # the nearest style of one basedOn chain wins
    both = bold("BoldPara", '<w:rStyle w:val="Big"/>')  # paragraph style and character style: a real toggle
    assert both.bold is None and "bold" in both.unresolved and both.size_pt == 12.0
    off = bold("BoldPara", '<w:rStyle w:val="Unbold"/>')
    assert off.bold is None and "bold" in off.unresolved
    assert bold("BoldPara", '<w:rStyle w:val="Big"/><w:b w:val="0"/>').bold is False  # direct formatting is absolute
    assert bold("A", '<w:rStyle w:val="Unbold"/>').bold is False  # nothing is bold


def test_a_basedon_loop_is_unresolved(doc_with):
    body = '<w:p><w:pPr><w:pStyle w:val="Loop1"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'
    doc = doc_with(STYLES, body)
    p = first(doc)
    assert "style_chain" in Resolver(doc).paragraph_format(p).unresolved
    assert "style_chain" in Resolver(doc).run_format(p.find(W + "r"), p).unresolved


def test_underline_colour_highlight_shading_strike_and_character_style(doc_with):
    loud = ('<w:p><w:r><w:rPr><w:u w:val="single"/><w:color w:val="FF0000"/><w:highlight w:val="yellow"/>'
            '<w:shd w:val="clear" w:fill="FFFF00"/><w:strike/></w:rPr><w:t>x</w:t></w:r></w:p>')
    fmt = run_of(doc_with, loud)
    assert (fmt.underline, fmt.color, fmt.highlight, fmt.shaded, fmt.strike) == (True, "FF0000", True, True, True)
    quiet = ('<w:p><w:r><w:rPr><w:u w:val="none"/><w:color w:val="auto"/><w:highlight w:val="none"/>'
             '<w:shd w:val="clear" w:fill="auto"/></w:rPr><w:t>x</w:t></w:r></w:p>')
    fmt = run_of(doc_with, quiet)
    assert (fmt.underline, fmt.color, fmt.highlight, fmt.shaded, fmt.strike) == (False, "auto", False, False, False)
    plain = run_of(doc_with, "<w:p><w:r><w:t>x</w:t></w:r></w:p>")
    assert (plain.underline, plain.color, plain.highlight, plain.shaded, plain.char_style) == (False, None, False, False, None)


def test_paragraph_border_and_tab_stops_are_merged_and_cleared(doc_with):
    header = ('<w:style w:type="paragraph" w:styleId="H"><w:name w:val="H"/><w:basedOn w:val="Normal"/><w:pPr>'
              '<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1"/></w:pBdr>'
              '<w:tabs><w:tab w:val="center" w:pos="4320"/><w:tab w:val="right" w:pos="8504"/></w:tabs></w:pPr></w:style>')
    body = ('<w:p><w:pPr><w:pStyle w:val="H"/><w:tabs><w:tab w:val="clear" w:pos="4320"/></w:tabs></w:pPr>'
            '<w:r><w:t>x</w:t></w:r></w:p>')
    doc = doc_with(STYLES + header, body)
    fmt = Resolver(doc).paragraph_format(first(doc))
    assert fmt.border_bottom == ("single", 4) and fmt.tabs == {8504: "right"}
```

Run: `uv run pytest tests/check/test_resolve.py -q`
Expected: FAIL，输出含 `No module named 'thesis_format.check.resolve'`

- [ ] **Step 2: 运行测试，确认失败**

（Step 1 末尾的 Run 已经确认失败。）

- [ ] **Step 3: 写实现**

写入 `src/thesis_format/check/resolve.py`：

```python
"""Effective formatting of a paragraph and of its runs (spec section 8).

Resolution order, lowest priority first: ``docDefaults``, the table style (for text in a table), the paragraph
style chain (``basedOn``, base first), for a run the character style chain, then the direct formatting.
Every attribute is merged on its own, so a style that sets only the size does not hide the font of the style
below it.

What is not resolved is said so (``unresolved``) and never guessed:

* a size that no level sets (Word falls back to 10 pt, which was not confirmed in the standard's text);
* a toggle property (bold, italic, strike) set "on" by two of the style types ``docDefaults``, table style,
  paragraph style, character style. ECMA-376 17.7.3 XORs the levels; the details were not confirmed, so the
  answer is "unresolved". Along one ``basedOn`` chain the nearest style wins; direct formatting is absolute;
* the conditional formatting of a table style (``w:tblStylePr``): only the properties it sets, and only where
  no paragraph style, character style or direct formatting sets them again;
* an indent that comes from a numbering level, spacing counted in lines, a ``basedOn`` loop;
* a theme font the theme part does not name. The East Asian theme font is the ``ea`` typeface of the theme if
  it has one, else the ``<a:font script=...>`` of the run's ``w:lang`` East Asian language; without a language
  and without an ``ea`` typeface there is no answer.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Optional

from docx.document import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from lxml import etree

from thesis_format.analyze.docx_reader import W, is_on, paragraph_style_id

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_FIRST = ("firstLine", "firstLineChars", "hanging", "hangingChars")
_SLOTS = (("ascii", "asciiTheme"), ("hAnsi", "hAnsiTheme"), ("eastAsia", "eastAsiaTheme"), ("cs", "cstheme"))
_SCRIPTS = {"zh-CN": "Hans", "zh-SG": "Hans", "zh-TW": "Hant", "zh-HK": "Hant", "ja-JP": "Jpan", "ko-KR": "Hang"}
_TOGGLES = (("b", "bold"), ("i", "italic"), ("strike", "strike"))
#: what a conditional table style can set -> the property that becomes unresolved
_RUN_CONDITIONAL = {"rFonts": "font", "sz": "size", "b": "bold", "i": "italic", "strike": "strike", "u": "underline",
                    "color": "color", "highlight": "highlight", "shd": "shading", "vertAlign": "superscript"}
_PARA_CONDITIONAL = {"jc": ("align",), "spacing": ("line", "before", "after"), "ind": ("indent",),
                     "pBdr": ("border",), "tabs": ("tabs",)}
Edge = tuple[str, int]  # (w:val, w:sz in 1/8 pt) of one border


@dataclass
class ParaFormat:
    align: str = "left"  # left | center | right | both | distribute
    line_rule: str = "auto"  # auto | exact | atLeast
    line: int = 240  # 240ths of a line for auto, twips for exact and atLeast
    before_pt: float = 0.0
    after_pt: float = 0.0
    first_chars: Optional[float] = None  # first-line indent in characters, negative for a hanging indent
    first_pt: Optional[float] = None  # the same in points
    left_chars: Optional[float] = None
    left_pt: Optional[float] = None
    border_bottom: Optional[Edge] = None
    tabs: dict = field(default_factory=dict)  # position in twips -> "left" | "center" | "right" ...
    unresolved: set = field(default_factory=set)


@dataclass
class RunFormat:
    ascii: Optional[str] = None
    hansi: Optional[str] = None
    east_asia: Optional[str] = None
    size_pt: Optional[float] = None  # None: no level sets a size
    bold: Optional[bool] = False  # None: unresolved
    italic: Optional[bool] = False
    strike: Optional[bool] = False
    superscript: bool = False
    underline: bool = False
    color: Optional[str] = None  # the w:val of w:color ("auto" when only a theme colour is given), None when not set
    highlight: bool = False
    shaded: bool = False
    char_style: Optional[str] = None
    unresolved: set = field(default_factory=set)


def parse_theme(blob: bytes) -> dict[str, str]:
    """Theme fonts by the names ``w:asciiTheme`` uses ("minorHAnsi", "minorEastAsia"…); script fonts as "minor:Hans"."""
    root = etree.fromstring(blob, etree.XMLParser(resolve_entities=False, no_network=True))
    fonts: dict[str, str] = {}
    for tag, prefix in (("majorFont", "major"), ("minorFont", "minor")):
        scheme = root.find(f".//{A}{tag}")
        if scheme is None:
            continue
        for child, names in (("latin", ("Ascii", "HAnsi")), ("ea", ("EastAsia",)), ("cs", ("Bidi",))):
            face = scheme.find(A + child)
            if face is not None:
                for name in names:
                    fonts[prefix + name] = face.get("typeface", "")
        for font in scheme.findall(A + "font"):
            fonts[f"{prefix}:{font.get('script')}"] = font.get("typeface", "")
    return fonts


def _doc_theme(doc: Document) -> dict[str, str]:
    for rel in doc.part.rels.values():
        if rel.reltype == RT.THEME and not rel.is_external:
            return parse_theme(rel.target_part.blob)
    return {}


def _int(value: Optional[str]) -> Optional[int]:
    try:
        return int(value) if value is not None else None
    except ValueError:
        return None


def _merge_ppr(props: dict, ppr: Optional[etree._Element]) -> None:
    if ppr is None:
        return
    jc = ppr.find(W + "jc")
    if jc is not None:
        props["jc"] = jc.get(W + "val")
    spacing = ppr.find(W + "spacing")
    if spacing is not None:
        for name in ("before", "after", "line", "lineRule", "beforeLines", "afterLines",
                     "beforeAutospacing", "afterAutospacing"):
            if spacing.get(W + name) is not None:
                props["sp." + name] = spacing.get(W + name)
    ind = ppr.find(W + "ind")
    if ind is not None:
        if any(ind.get(W + name) is not None for name in _FIRST):
            for name in _FIRST:  # a first-line indent and a hanging indent replace each other
                props.pop("ind." + name, None)
        for name in _FIRST + ("left", "leftChars", "start", "startChars"):
            if ind.get(W + name) is not None:
                props["ind." + {"start": "left", "startChars": "leftChars"}.get(name, name)] = ind.get(W + name)
    num = ppr.find(f"{W}numPr/{W}numId")
    if num is not None:
        props["numId"] = num.get(W + "val")
    bottom = ppr.find(f"{W}pBdr/{W}bottom")
    if bottom is not None:
        props["bdr.bottom"] = (bottom.get(W + "val", "nil"), _int(bottom.get(W + "sz")) or 0)
    tabs = props.setdefault("tabs", {})
    for tab in ppr.findall(f"{W}tabs/{W}tab"):
        pos = _int(tab.get(W + "pos"))
        if pos is None:
            continue
        if tab.get(W + "val") == "clear":
            tabs.pop(pos, None)
        else:
            tabs[pos] = tab.get(W + "val", "left")


def _merge_rpr(slots: dict, props: dict, rpr: Optional[etree._Element]) -> None:
    """Everything but the toggle properties (those are decided level by level, see ``_toggle``)."""
    if rpr is None:
        return
    fonts = rpr.find(W + "rFonts")
    if fonts is not None:
        for slot, theme_attr in _SLOTS:
            if fonts.get(W + theme_attr):  # a theme name beats the explicit name in the same element
                slots[slot] = ("theme", fonts.get(W + theme_attr))
            elif fonts.get(W + slot) is not None:
                slots[slot] = ("font", fonts.get(W + slot))
    size = rpr.find(W + "sz")
    if size is not None and _int(size.get(W + "val")) is not None:
        props["sz"] = _int(size.get(W + "val"))
    for tag, key in (("vertAlign", "vertAlign"),):
        if rpr.find(W + tag) is not None:
            props[key] = rpr.find(W + tag).get(W + "val")
    lang = rpr.find(W + "lang")
    if lang is not None and lang.get(W + "eastAsia"):
        props["lang"] = lang.get(W + "eastAsia")
    underline = rpr.find(W + "u")
    if underline is not None:
        props["u"] = underline.get(W + "val", "single") != "none"
    color = rpr.find(W + "color")
    if color is not None:
        props["color"] = color.get(W + "val") or "auto"
    highlight = rpr.find(W + "highlight")
    if highlight is not None:
        props["highlight"] = highlight.get(W + "val", "yellow") != "none"
    shading = rpr.find(W + "shd")
    if shading is not None:
        props["shd"] = shading.get(W + "val") != "nil" and (shading.get(W + "fill") or "auto").lower() not in ("auto", "ffffff")


def _nearest(rprs: list, tag: str) -> Optional[bool]:
    """The value of a toggle property at the nearest level of one style chain (``rprs`` is base first)."""
    for rpr in reversed(rprs):
        if rpr is not None and rpr.find(W + tag) is not None:
            return is_on(rpr.find(W + tag))
    return None


def _toggle(levels: list[list], direct: Optional[etree._Element], tag: str) -> Optional[bool]:
    """A toggle property: direct formatting is absolute; one style level that says so decides; several levels
    that all say "off" are off; any other mix is a real toggle (None, unresolved)."""
    value = _nearest([direct], tag)
    if value is not None:
        return value
    said = [v for v in (_nearest(rprs, tag) for rprs in levels) if v is not None]
    if len(said) <= 1:
        return said[0] if said else False
    return False if set(said) == {False} else None


def _merge_borders(out: dict[str, Edge], node: Optional[etree._Element]) -> None:
    if node is None:
        return
    for edge in node:
        out[etree.QName(edge).localname] = (edge.get(W + "val", "nil"), _int(edge.get(W + "sz")) or 0)


def _tags(node: Optional[etree._Element]) -> set[str]:
    return {etree.QName(c).localname for c in node} if node is not None else set()


class Resolver:
    """Reads the effective format of the paragraphs and runs of one document."""

    def __init__(self, doc: Document, theme: Optional[dict[str, str]] = None):
        root = doc.styles.element
        self._styles = {s.get(W + "styleId"): s for s in root.findall(W + "style")}
        defaults = root.find(W + "docDefaults")
        self._ppr0 = defaults.find(f"{W}pPrDefault/{W}pPr") if defaults is not None else None
        self._rpr0 = defaults.find(f"{W}rPrDefault/{W}rPr") if defaults is not None else None
        self._default_paragraph = next(
            (sid for sid, s in self._styles.items()
             if s.get(W + "type") == "paragraph" and s.get(W + "default") in ("1", "true", "on")), None)
        self._theme = _doc_theme(doc) if theme is None else theme
        self._cyclic: set = set()  # ids of styles whose basedOn chain loops

    def _chain(self, style_id: Optional[str]) -> list[etree._Element]:
        """The style and the styles it is based on, base first."""
        found: list[etree._Element] = []
        seen: set = set()
        start = style_id
        while style_id and style_id in self._styles:
            if style_id in seen:
                self._cyclic.add(start)
                break
            seen.add(style_id)
            style = self._styles[style_id]
            found.append(style)
            based = style.find(W + "basedOn")
            style_id = based.get(W + "val") if based is not None else None
        return found[::-1]

    def _table_chain(self, node: etree._Element) -> tuple[list[etree._Element], set[str], set[str], bool]:
        """The style chain of the table ``node`` lies in; the pPr and rPr properties its conditional formatting sets;
        whether the chain loops."""
        table = next(node.iterancestors(W + "tbl"), None) if node.tag != W + "tbl" else node
        if table is None:
            return [], set(), set(), False
        style = table.find(f"{W}tblPr/{W}tblStyle")
        style_id = style.get(W + "val") if style is not None else None
        chain = self._chain(style_id)
        ptags: set[str] = set()
        rtags: set[str] = set()
        for s in chain:
            for cond in s.findall(W + "tblStylePr"):
                ptags |= _tags(cond.find(W + "pPr"))
                rtags |= _tags(cond.find(W + "rPr"))
        return chain, ptags, rtags, style_id in self._cyclic

    def paragraph_format(self, p: etree._Element) -> ParaFormat:
        props: dict = {}
        unresolved: set = set()
        _merge_ppr(props, self._ppr0)
        table_chain, ptags, _, table_loops = self._table_chain(p)
        for style in table_chain:
            _merge_ppr(props, style.find(W + "pPr"))
        style_id = paragraph_style_id(p) or self._default_paragraph
        chain = self._chain(style_id)
        if table_loops or style_id in self._cyclic:
            unresolved.add("style_chain")
        above = [s.find(W + "pPr") for s in chain]
        for ppr in above:
            _merge_ppr(props, ppr)
        direct = p.find(W + "pPr")
        _merge_ppr(props, direct)
        above.append(direct)
        for tag, names in _PARA_CONDITIONAL.items():  # a conditional table style that nothing above overrides
            if tag in ptags and not any(ppr is not None and ppr.find(W + tag) is not None for ppr in above):
                unresolved.update(names)
        fmt = ParaFormat(unresolved=unresolved)
        jc = props.get("jc") or "left"
        fmt.align = {"start": "left", "end": "right"}.get(jc, jc)
        fmt.line_rule = props.get("sp.lineRule", "auto")
        if "sp.line" in props:
            line = _int(props["sp.line"])
            if line is None:
                unresolved.add("line")
            else:
                fmt.line = line
        for key, attr in (("before", "before_pt"), ("after", "after_pt")):
            twips = _int(props.get("sp." + key, "0"))
            lines = props.get(f"sp.{key}Lines", "0") not in ("0", None)
            auto = props.get(f"sp.{key}Autospacing", "0").lower() in ("1", "true", "on")
            if twips is None or lines or auto:
                unresolved.add(key)
            else:
                setattr(fmt, attr, twips / 20)
        own_indent = direct is not None and direct.find(W + "ind") is not None
        if props.get("numId") not in (None, "0") and not own_indent:
            unresolved.add("indent")
        else:
            _read_indent(props, fmt)
        fmt.border_bottom = props.get("bdr.bottom")
        fmt.tabs = dict(props.get("tabs", {}))
        return fmt

    def run_format(self, r: etree._Element, p: etree._Element) -> RunFormat:
        slots: dict = {}
        props: dict = {}
        unresolved: set = set()
        table_chain, _, rtags, table_loops = self._table_chain(p)
        style_id = paragraph_style_id(p) or self._default_paragraph
        paragraph = self._chain(style_id)
        char = r.find(f"{W}rPr/{W}rStyle")
        char_id = char.get(W + "val") if char is not None else None
        character = self._chain(char_id)
        if table_loops or style_id in self._cyclic or (char_id is not None and char_id in self._cyclic):
            unresolved.add("style_chain")
        direct = r.find(W + "rPr")
        levels = {"defaults": [self._rpr0], "table": [s.find(W + "rPr") for s in table_chain],
                  "paragraph": [s.find(W + "rPr") for s in paragraph], "character": [s.find(W + "rPr") for s in character]}
        for rprs in levels.values():
            for rpr in rprs:
                _merge_rpr(slots, props, rpr)
        _merge_rpr(slots, props, direct)
        above = levels["paragraph"] + levels["character"] + [direct]
        for tag, name in _RUN_CONDITIONAL.items():  # a conditional table style that nothing above overrides
            if tag in rtags and not any(rpr is not None and rpr.find(W + tag) is not None for rpr in above):
                unresolved.add(name)
        lang = props.get("lang")
        fmt = RunFormat(
            ascii=self._font(slots, "ascii", lang, unresolved), hansi=self._font(slots, "hAnsi", lang, unresolved),
            east_asia=self._font(slots, "eastAsia", lang, unresolved),
            size_pt=props["sz"] / 2 if "sz" in props else None,
            superscript=props.get("vertAlign") == "superscript", underline=props.get("u", False),
            color=props.get("color"), highlight=props.get("highlight", False), shaded=props.get("shd", False),
            char_style=char_id)
        if fmt.size_pt is None:
            unresolved.add("size")
        for tag, name in _TOGGLES:
            value = _toggle(list(levels.values()), direct, tag)
            if value is None:
                unresolved.add(name)
            setattr(fmt, name, None if name in unresolved else value)
        fmt.unresolved = unresolved
        return fmt

    def _font(self, slots: dict, slot: str, lang: Optional[str], unresolved: set) -> Optional[str]:
        if slot not in slots:
            return None
        kind, value = slots[slot]
        if kind == "font":
            return value
        name = self._theme.get(value)
        if name:
            return name
        script = _SCRIPTS.get(lang or "")
        if value.endswith("EastAsia") and script:  # the East Asian theme font is named per script
            name = self._theme.get(f"{value[:5]}:{script}")
            if name:
                return name
        unresolved.add("font")
        return None

    def table_borders(self, tbl: etree._Element) -> tuple[dict[str, Edge], dict[str, Edge], bool]:
        """``(direct, styled, conditional)``: the borders written on the table, the borders its style chain gives it,
        and whether a conditional part of the style may change borders as well."""
        chain, _, _, _ = self._table_chain(tbl)
        direct: dict[str, Edge] = {}
        styled: dict[str, Edge] = {}
        _merge_borders(direct, tbl.find(f"{W}tblPr/{W}tblBorders"))
        for style in chain:
            _merge_borders(styled, style.find(f"{W}tblPr/{W}tblBorders"))
        conditional = any(c.find(f"{W}tblPr/{W}tblBorders") is not None or c.find(f"{W}tcPr/{W}tcBorders") is not None
                          for s in chain for c in s.findall(W + "tblStylePr"))
        return direct, styled, conditional


def _read_indent(props: dict, fmt: ParaFormat) -> None:
    if props.get("ind.firstLineChars") is not None and _int(props["ind.firstLineChars"]) is not None:
        fmt.first_chars = _int(props["ind.firstLineChars"]) / 100
    elif props.get("ind.hangingChars") is not None and _int(props["ind.hangingChars"]) is not None:
        fmt.first_chars = -_int(props["ind.hangingChars"]) / 100
    if _int(props.get("ind.firstLine")) is not None:
        fmt.first_pt = _int(props["ind.firstLine"]) / 20
    elif _int(props.get("ind.hanging")) is not None:
        fmt.first_pt = -_int(props["ind.hanging"]) / 20
    if _int(props.get("ind.leftChars")) is not None:
        fmt.left_chars = _int(props["ind.leftChars"]) / 100
    if _int(props.get("ind.left")) is not None:
        fmt.left_pt = _int(props["ind.left"]) / 20
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/check/test_resolve.py -q`
Expected: PASS，输出含 `15 passed`

- [ ] **Step 5: 提交**

提交：

```bash
git add src/thesis_format/check/resolve.py tests/check/conftest.py tests/check/test_resolve.py
git commit -q -m "feat(check): resolve the effective paragraph and run format" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 3: 检查用的文档视图（段落角色、章节、位置）

**Files:**
- Create: `src/thesis_format/check/context.py`
- Modify: `tests/check/conftest.py`（追加 `edited` fixture）
- Test: `tests/check/test_context.py`

`Context` 把文档读成 `Block` 列表：每块有序号（和 `structure.json` 的 `index` 一致，从 1 起，数正文里的段落、表格、内容控件）、角色、置信度、所在章名、所在分节。角色来源按优先级：① `--structure` 给的 `structure.json`（它的 sha256 和块数必须对得上这个文件）；② 复用 `analyze_docx` 自动识别；③ 自动识别也失败（比如文件有修订）时，所有块的角色是 `unknown`，依赖角色的规则跳过，报一条警告。

- [ ] **Step 1: 写失败的测试**

在 `tests/check/conftest.py` 中，把：

```python
import pytest
from docx.oxml import parse_xml
```

替换为：

```python
import pytest
from docx import Document
from docx.oxml import parse_xml
```

追加到 `tests/check/conftest.py` 末尾：

```python


@pytest.fixture()
def edited(tmp_path, built_sample):
    """``edited(change)``: a copy of the built sample thesis after ``change(doc)`` ran on it; returns its path."""

    def make(change, name: str = "edited.docx"):
        work, _, _ = built_sample
        doc = Document(str(work / "thesis.docx"))
        change(doc)
        out = tmp_path / name
        doc.save(str(out))
        return out

    return make
```

写入 `tests/check/test_context.py`：

```python
import json

from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from thesis_format.analyze.docx_analyzer import analyze_docx
from thesis_format.analyze.docx_reader import body_blocks
from thesis_format.check.context import build_context
from thesis_format.check.report import WARNING, Report


def context(path, profile, structure=None):
    return build_context(path, profile, structure, Report(source=path.name, school="bigc"))


def test_blocks_carry_role_chapter_section_and_place(built_sample):
    work, profile, _ = built_sample
    ctx = context(work / "thesis.docx", profile)
    assert ctx.has_roles and len(ctx.blocks) == 94
    chapter = ctx.blocks[20]
    assert (chapter.index, chapter.role) == (21, "heading_1")
    assert ctx.blocks[22].chapter == "第1章 引言"  # the nearest chapter heading, blanks collapsed
    assert (ctx.blocks[3].section, ctx.blocks[4].section) == (1, 2)  # block 4 ends section 1
    assert not ctx.blocks[22].in_appendix and ctx.blocks[77].in_appendix  # 附录A 的内容
    assert not ctx.blocks[81].in_appendix  # 致谢 ends the appendix
    assert ctx.blocks[22].where == "第 23 块「印刷品在生产过程中容易出现墨…」（第1章 引言）"
    assert ctx.report.roles_from == "自动识别（analyze）"


def test_a_matching_structure_json_gives_the_roles(built_sample, tmp_path):
    work, profile, _ = built_sample
    structure = tmp_path / "s.json"
    analyze_docx(work / "thesis.docx", structure)
    data = json.loads(structure.read_text(encoding="utf-8"))
    data["blocks"][22].update(role="list_item", confirmed=True)
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    ctx = context(work / "thesis.docx", profile, structure)
    assert ctx.blocks[22].role == "list_item" and ctx.blocks[22].confirmed
    assert "s.json" in ctx.report.roles_from and "1 个块已人工确认" in ctx.report.roles_from


def test_a_structure_json_of_another_file_is_ignored_with_a_warning(built_sample, tmp_path):
    work, profile, _ = built_sample
    structure = tmp_path / "s.json"
    analyze_docx(work / "thesis.docx", structure)
    data = json.loads(structure.read_text(encoding="utf-8"))
    data["sha256"] = "0" * 64
    structure.write_text(json.dumps(data), encoding="utf-8")
    ctx = context(work / "thesis.docx", profile, structure)
    assert ctx.has_roles and ctx.report.roles_from == "自动识别（analyze）"
    assert ctx.report.codes(WARNING) == ["roles.structure_mismatch"]


def test_a_file_the_analyzer_refuses_has_no_roles(edited, built_sample):
    _, profile, _ = built_sample

    def add_revision(doc):
        paragraph = body_blocks(doc)[22]
        paragraph.append(parse_xml(
            f'<w:ins {nsdecls("w")} w:id="901" w:author="a" w:date="2026-01-01T00:00:00Z"><w:r><w:t>新</w:t></w:r></w:ins>'))

    ctx = context(edited(add_revision), profile)
    assert not ctx.has_roles and len(ctx.blocks) == 94
    assert {b.role for b in ctx.blocks} == {"unknown"}
    assert ctx.report.codes(WARNING) == ["roles.unavailable"]
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/check/test_context.py -q`
Expected: FAIL，输出含 `No module named 'thesis_format.check.context'`

- [ ] **Step 3: 写实现**

写入 `src/thesis_format/check/context.py`：

```python
"""The document as the checks see it: blocks with their role, chapter and section."""
from __future__ import annotations

import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from docx.document import Document
from lxml import etree

from thesis_format.analyze.docx_analyzer import analyze_docx
from thesis_format.analyze.docx_preflight import open_docx
from thesis_format.analyze.docx_reader import W, body_blocks, in_textbox, norm, para_text
from thesis_format.check.report import WARNING, Report
from thesis_format.check.resolve import Resolver
from thesis_format.errors import BuildError
from thesis_format.profile import Profile
from thesis_format.structure import LOW_CONFIDENCE, StructureError, load_structure, sha256_of

UNKNOWN = "unknown"
#: roles whose text starts a new chapter or part (the "chapter" shown in a report location)
_CHAPTER_ROLES = ("heading_1", "conclusion", "references_heading", "acknowledgement", "appendix_heading")
#: roles that end an appendix
_APPENDIX_ENDS = ("heading_1", "conclusion", "references_heading", "acknowledgement")


@dataclass
class Block:
    index: int  # 1-based, the same number structure.json uses
    element: etree._Element
    role: str
    confidence: float
    confirmed: bool
    text: str
    chapter: str  # text of the nearest chapter or part title above (or at) this block
    in_appendix: bool
    section: int  # 1-based section the block belongs to

    @property
    def is_table(self) -> bool:
        return self.element.tag != W + "p"

    @property
    def low_confidence(self) -> bool:
        """The role is a guess: format problems of such a block are warnings, not errors."""
        return self.confidence < LOW_CONFIDENCE and not self.confirmed

    @property
    def where(self) -> str:
        excerpt = " ".join(self.text.split())
        if len(excerpt) > 14:
            excerpt = excerpt[:14] + "…"
        place = f"第 {self.index} 块" + (f"「{excerpt}」" if excerpt else "")
        return place + (f"（{self.chapter}）" if self.chapter else "")

    def paragraphs(self) -> list[etree._Element]:
        """The paragraph itself, or every paragraph of a table or content control (text boxes excluded)."""
        if self.element.tag == W + "p":
            return [self.element]
        return [p for p in self.element.iter(W + "p") if not in_textbox(p)]


@dataclass
class Context:
    path: Path
    doc: Document
    profile: Profile
    report: Report
    blocks: list[Block]
    has_roles: bool
    resolver: Resolver
    _footnotes: Optional[dict] = field(default=None, repr=False)

    def footnote_paragraphs(self, note_id: str) -> list[etree._Element]:
        """The paragraphs of footnote ``note_id`` (empty when the document has no such footnote)."""
        if self._footnotes is None:
            self._footnotes = {}
            for part in self.doc.part.package.iter_parts():
                if str(part.partname) == "/word/footnotes.xml":
                    root = etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False, no_network=True))
                    for note in root.findall(W + "footnote"):
                        self._footnotes[note.get(W + "id")] = list(note.iter(W + "p"))
        return self._footnotes.get(note_id, [])


def _read_roles(path: Path, structure_path: Optional[Path], count: int, report: Report):
    """``(roles, where they came from)``; roles is a list of ``(role, confidence, confirmed)`` or None."""
    if structure_path is not None:
        try:
            structure = load_structure(structure_path)
        except StructureError as exc:
            report.add(WARNING, "roles.structure_mismatch", f"structure.json 读不了（{exc}），改用自动识别")
        else:
            if structure.sha256 == sha256_of(path) and len(structure.blocks) == count:
                confirmed = sum(1 for b in structure.blocks if b.confirmed)
                return ([(b.role, b.confidence, b.confirmed) for b in structure.blocks],
                        f"{structure_path.name}（{confirmed} 个块已人工确认）")
            report.add(WARNING, "roles.structure_mismatch",
                       f"{structure_path.name} 对应的不是这个文件（sha256 或块数不一致），改用自动识别")
    with tempfile.TemporaryDirectory() as folder:
        try:
            analysis = analyze_docx(path, Path(folder) / "structure.json")
        except BuildError as exc:
            report.add(WARNING, "roles.unavailable", f"没法自动识别段落角色，格式、引用、编号检查已跳过：{exc}")
            return None, "无（识别失败）"
    return [(b.role, b.confidence, b.confirmed) for b in analysis.structure.blocks], "自动识别（analyze）"


def _title_set(profile: Profile) -> set[str]:
    keys = ("abstract", "abstract_en", "toc", "figures", "tables", "symbols")
    titles = {profile.parts[k].title for k in keys}
    titles |= {f.text for f in (profile.declaration.fragments if profile.declaration else []) if f.kind == "title"}
    return {norm(t).lower() for t in titles}


def build_context(path: Path, profile: Profile, structure_path: Optional[Path], report: Report) -> Context:
    doc = open_docx(str(path))
    elements = body_blocks(doc)
    roles, report.roles_from = _read_roles(path, structure_path, len(elements), report)
    titles = _title_set(profile)
    blocks: list[Block] = []
    chapter, in_appendix, section = "", False, 1
    for n, element in enumerate(elements, start=1):
        role, confidence, confirmed = roles[n - 1] if roles else (UNKNOWN, 0.0, False)
        if element.tag == W + "p":
            text = para_text(element)
        else:
            text = " ".join(para_text(p) for p in element.iter(W + "p") if not in_textbox(p))
        if role in _CHAPTER_ROLES or (role in ("discard", UNKNOWN) and norm(text).lower() in titles):
            chapter = " ".join(text.split())
        if role in _APPENDIX_ENDS:
            in_appendix = False
        elif role == "appendix_heading":
            in_appendix = True
        blocks.append(Block(n, element, role, confidence, confirmed, text, chapter, in_appendix, section))
        if element.tag == W + "p" and element.find(f"{W}pPr/{W}sectPr") is not None:
            section += 1
    return Context(path, doc, profile, report, blocks, roles is not None, Resolver(doc))
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/check/test_context.py -q`
Expected: PASS，输出含 `4 passed`

- [ ] **Step 5: 提交**

提交：

```bash
git add src/thesis_format/check/context.py tests/check
git commit -q -m "feat(check): read the document as blocks with role, chapter and section" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 4: 段落和文字的格式检查

**Files:**
- Create: `src/thesis_format/check/rules_format.py`
- Create: `tests/check/check_helpers.py`
- Modify: `tests/check/conftest.py`（追加 `docx_path`、`apply_rule` fixture）
- Test: `tests/check/test_rules_format.py`

每个段落按角色找到应有的样式（`profile.styles` 里的一项），再和 `Resolver` 读出的实际格式比：对齐、行距、段前段后、首行缩进、左缩进（参考文献比悬挂缩进），每个文字片段（run）比中文字体、西文字体、字号、加粗；整段斜体给警告。角色是低置信度且没人确认的块，所有格式错误降为警告。

角色到样式的对应：`discard` 角色里的部分标题（摘要、ABSTRACT、目录、图清单、表清单）和声明页段落，按标题文字和声明原文找样式，因为 analyze 把它们丢弃（build 会重新生成），但它们的格式仍然要对。表格里的文字只查字体、字号（五号或小五，同一张表内统一）和单倍行距，不查对齐。

- [ ] **Step 1: 写测试用的修改函数和 fixture**

写入 `tests/check/check_helpers.py`：

```python
"""Small edits of a built document, used to plant exactly one known problem."""
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

from thesis_format.analyze.docx_reader import W, body_blocks


def block(doc, index: int):
    """The body block with this 1-based index (the number a report location and structure.json use)."""
    return body_blocks(doc)[index - 1]


def _put(parent, xml: str) -> None:
    node = parse_xml(f'<w:x {nsdecls("w")}>{xml}</w:x>')[0]
    old = parent.find(node.tag)
    if old is not None:
        parent.remove(old)
    parent.append(node)


def text_runs(p) -> list:
    return [r for r in p.iter(qn("w:r")) if r.find(qn("w:t")) is not None]


def set_ppr(doc, index: int, xml: str) -> None:
    """Direct paragraph property, e.g. ``'<w:jc w:val="center"/>'``; replaces the same property if present."""
    p = block(doc, index)
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = parse_xml(f'<w:pPr {nsdecls("w")}/>')
        p.insert(0, ppr)
    _put(ppr, xml)


def set_rpr(doc, index: int, xml: str, every: bool = False) -> None:
    """Direct run property on the first text run of the block (on every text run with ``every``)."""
    runs = text_runs(block(doc, index))
    for run in (runs if every else runs[:1]):
        rpr = run.find(qn("w:rPr"))
        if rpr is None:
            rpr = parse_xml(f'<w:rPr {nsdecls("w")}/>')
            run.insert(0, rpr)
        _put(rpr, xml)
```

在 `tests/check/conftest.py` 中，把：

```python
@pytest.fixture()
def edited(tmp_path, built_sample):
```

替换为：

```python
@pytest.fixture()
def docx_path(built_sample):
    """The built sample thesis (never modify it; use ``edited``)."""
    return built_sample[0] / "thesis.docx"


@pytest.fixture()
def apply_rule(built_sample):
    """``apply_rule(path, *rules, structure=None)``: build the context of a file, run the rules, return the report."""
    from thesis_format.check.context import build_context
    from thesis_format.check.report import Report

    def run(path, *rules, structure=None):
        report = Report(source=path.name, school="bigc")
        ctx = build_context(path, built_sample[1], structure, report)
        for rule in rules:
            rule(ctx)
        return report

    return run


@pytest.fixture()
def edited(tmp_path, built_sample):
```

- [ ] **Step 2: 写失败的测试**

写入 `tests/check/test_rules_format.py`：

```python
import json
from types import SimpleNamespace

import pytest

from check_helpers import set_ppr, set_rpr
from thesis_format.analyze.docx_analyzer import analyze_docx
from thesis_format.check.report import ERROR, WARNING
from thesis_format.check.rules_format import _target, check_format


def test_the_built_sample_has_no_format_finding(docx_path, apply_rule):
    report = apply_rule(docx_path, check_format)
    assert report.findings == []
    assert report.undetermined == {}


def test_body_font_size(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_rpr(d, 23, '<w:sz w:val="21"/>')), check_format)
    assert report.codes() == ["format.size"]
    message = report.of(ERROR)[0].message
    assert "正文字号是五号" in message and "应为小四" in message
    assert report.of(ERROR)[0].where.startswith("第 23 块")


def test_line_spacing_alignment_and_indent(edited, apply_rule):
    def change(doc):
        set_ppr(doc, 23, '<w:spacing w:line="360" w:lineRule="auto"/>')
        set_ppr(doc, 25, '<w:jc w:val="center"/>')
        set_ppr(doc, 26, '<w:ind w:firstLine="0" w:firstLineChars="0"/>')

    report = apply_rule(edited(change), check_format)
    assert sorted(report.codes()) == ["format.align", "format.first_line", "format.line"]
    messages = " ".join(f.message for f in report.of(ERROR))
    assert "行距是1.5 倍行距，应为固定值 20 磅" in messages
    assert "对齐方式是居中，应为左对齐" in messages
    assert "首行缩进是无，应为2 字符" in messages


def test_fonts_and_bold(edited, apply_rule):
    def change(doc):
        set_rpr(doc, 22, '<w:rFonts w:eastAsia="楷体"/>', every=True)  # a heading
        set_rpr(doc, 47, '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>', every=True)  # latin text in a body paragraph
        set_rpr(doc, 26, "<w:b/>")

    report = apply_rule(edited(change), check_format)
    assert sorted(report.codes()) == ["format.bold", "format.font_cjk", "format.font_latin"]


def test_font_aliases_count_as_the_same_font(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_rpr(d, 23, '<w:rFonts w:eastAsia="SimSun"/>')), check_format)
    assert report.findings == []


def test_whole_paragraph_italic_is_a_warning(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_rpr(d, 26, "<w:i/>", every=True)), check_format)
    assert report.codes() == [] and report.codes(WARNING) == ["format.italic"]


def test_reference_entries_need_the_hanging_indent(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_ppr(d, 64, '<w:ind w:left="0" w:hanging="0"/>')), check_format)
    assert report.codes() == ["format.hanging"]
    assert "[1]" in report.of(ERROR)[0].message and "0.64 厘米" in report.of(ERROR)[0].message


def test_generated_titles_and_declaration_are_checked_too(edited, apply_rule):
    def change(doc):
        set_rpr(doc, 1, '<w:sz w:val="21"/>')  # the title 摘要, a discarded block for analyze
        set_ppr(doc, 85, '<w:jc w:val="right"/>')  # a paragraph of the declaration

    report = apply_rule(edited(change), check_format)
    assert sorted(report.codes()) == ["format.align", "format.size"]


def test_low_confidence_blocks_only_warn(edited, apply_rule, tmp_path):
    path = edited(lambda d: set_rpr(d, 23, '<w:sz w:val="21"/>'))
    structure = tmp_path / "s.json"
    analyze_docx(path, structure)
    data = json.loads(structure.read_text(encoding="utf-8"))
    data["blocks"][22]["confidence"] = 0.5
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    report = apply_rule(path, check_format, structure=structure)
    assert report.codes() == [] and report.codes(WARNING) == ["format.size"]
    assert report.of(WARNING)[0].message.endswith("（段落角色未确认）")
    data["blocks"][22]["confirmed"] = True  # once a person confirmed the role, the problem is an error again
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert apply_rule(path, check_format, structure=structure).codes() == ["format.size"]


def test_table_text_size_must_be_one_of_the_two_allowed_sizes(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_rpr(d, 52, '<w:sz w:val="28"/>')), check_format)  # a cell of 表3-1
    assert report.codes() == ["format.size"]
    assert "表内文字字号是" in report.of(ERROR)[0].message


@pytest.mark.parametrize("xml, code", [
    ('<w:u w:val="single"/>', "format.underline"),
    ("<w:strike/>", "format.strike"),
    ('<w:color w:val="0000FF"/>', "format.color"),
    ('<w:highlight w:val="yellow"/>', "format.highlight"),
    ('<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>', "format.shading"),
    ('<w:rStyle w:val="Strong"/>', "format.char_style"),
])
def test_formats_the_template_does_not_keep_are_reported(edited, apply_rule, xml, code):
    report = apply_rule(edited(lambda d: set_rpr(d, 23, xml)), check_format)
    assert report.codes() == [code]


def test_paragraph_shading_is_reported(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_ppr(d, 23, '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>')), check_format)
    assert report.codes() == ["format.shading"]


def test_the_character_styles_the_program_writes_itself_are_allowed(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_rpr(d, 23, '<w:rStyle w:val="FootnoteReference"/>')), check_format)
    assert report.findings == []


CONDITIONAL = """
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"
  w:cs="Times New Roman"/><w:sz w:val="21"/></w:rPr></w:rPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="table" w:styleId="Fancy"><w:name w:val="Fancy"/>
  <w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>
"""


def test_a_conditional_table_style_leaves_only_the_property_it_sets_open(doc_with, apply_rule, tmp_path):
    cell = "<w:tc><w:p><w:r><w:t>甲乙 abc</w:t></w:r></w:p></w:tc>"
    body = f'<w:tbl><w:tblPr><w:tblStyle w:val="Fancy"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>{cell}</w:tr></w:tbl>'
    path = tmp_path / "conditional.docx"
    doc_with(CONDITIONAL, body).save(str(path))
    report = apply_rule(path, check_format)
    assert report.findings == [] and set(report.undetermined) == {"加粗"}  # fonts and size are checked, bold is not


def test_the_symbol_title_is_checked_when_analyze_discards_it(built_sample):
    ctx = SimpleNamespace(profile=built_sample[1])
    block = SimpleNamespace(role="discard", text="主要符号说明", in_appendix=False)
    assert _target(ctx, block, {}) == ("heading_1", "部分标题")
```

Run: `uv run pytest tests/check/test_rules_format.py -q`
Expected: FAIL，输出含 `No module named 'thesis_format.check.rules_format'`

- [ ] **Step 3: 写实现**

写入 `src/thesis_format/check/rules_format.py`：

```python
"""Format check: the effective format of every paragraph against the profile (spec section 8)."""
from __future__ import annotations

import re
from typing import Optional

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_reader import M, W, norm, runs_of
from thesis_format.check.context import Block, Context
from thesis_format.check.report import ERROR, MANUAL, WARNING
from thesis_format.check.resolve import ParaFormat
from thesis_format.layout.styles import HYPERLINK_ID, STYLE_IDS
from thesis_format.placeholders import PLACEHOLDER_COLOR, contains_placeholder
from thesis_format.profile import FONT_SIZE_PT, Length, StyleSpec

#: role -> (profile style key, what the messages call it)
_ROLE_STYLE = {
    "heading_1": ("heading_1", "一级标题"), "conclusion": ("heading_1", "结论标题"),
    "references_heading": ("heading_1", "参考文献标题"), "acknowledgement": ("heading_1", "致谢标题"),
    "appendix_heading": ("heading_1", "附录标题行"), "heading_2": ("heading_2", "二级标题"),
    "heading_3": ("heading_3", "三级标题"), "appendix_title": ("appendix_title", "附录标题"),
    "abstract": ("body", "摘要正文"), "abstract_en": ("body", "英文摘要正文"),
    "keywords": ("keywords", "关键词"), "keywords_en": ("keywords", "英文关键词"),
    "body": ("body", "正文"), "list_item": ("body", "正文"), "figure": ("figure", "图"),
    "figure_caption": ("figure_caption", "图题"), "table_caption": ("table_caption", "表题"),
    "reference_item": ("reference", "参考文献条目"), "equation": ("equation", "公式"),
}
_DECLARATION_STYLE = {"title": "decl_title", "para": "decl_body", "line": "decl_line"}
_JC = {"left": "left", "center": "center", "right": "right", "justify": "both"}
_ALIGN_NAME = {"left": "左对齐", "center": "居中", "right": "右对齐", "both": "两端对齐", "distribute": "分散对齐"}
_SIZE_NAME = {pt: name for name, pt in FONT_SIZE_PT.items()}
_CANON = {"simsun": "宋体", "simhei": "黑体"}  # the English names of the two school fonts
_CJK = re.compile(r"[\u2e80-\u9fff\uff00-\uffef]")  # CJK letters, CJK punctuation and full-width forms
_LATIN = re.compile(r"[A-Za-z0-9]")
_CM = 72 / 2.54  # points per centimetre
_LATEX_RED = "FF0000"  # the colour of a LaTeX formula that could not be converted (layout/equations.py)


def size_name(pt: float) -> str:
    name = _SIZE_NAME.get(pt)
    return f"{name}（{pt:g} 磅）" if name else f"{pt:g} 磅"


def same_font(actual: Optional[str], expected: str) -> bool:
    def canon(name: str) -> str:
        return _CANON.get(name.strip().lower(), name.strip().lower())

    return actual is not None and canon(actual) == canon(expected)


class _Emit:
    """Adds the problems of one block; a problem the block has twice is reported once."""

    def __init__(self, ctx: Context, block: Block):
        self.ctx, self.block, self._seen = ctx, block, set()

    def __call__(self, code: str, message: str) -> None:
        if (code, message) in self._seen:
            return
        self._seen.add((code, message))
        if self.block.low_confidence:  # the role is a guess: the format problem may be a misread role
            self.ctx.report.add(WARNING, code, message + "（段落角色未确认）", self.block.where)
        else:
            self.ctx.report.add(ERROR, code, message, self.block.where)

    def undetermined(self, prop: str) -> None:
        self.ctx.report.mark_undetermined(prop)


def _line_text(rule: str, line: int) -> str:
    if rule == "auto":
        return "单倍行距" if line == 240 else f"{line / 240:g} 倍行距"
    return ("固定值" if rule == "exact" else "最小值") + f" {line / 20:g} 磅"


def _length_text(length: Optional[Length]) -> str:
    if length is None:
        return "无"
    return f"{length.value:g} 字符" if length.is_chars else f"{length.pt() / _CM:.2f} 厘米"


def _actual_indent(chars: Optional[float], pts: Optional[float]) -> str:
    if chars:
        return f"{chars:g} 字符"
    return f"{pts / _CM:.2f} 厘米" if pts else "无"


def _same_indent(expected: Optional[Length], chars: Optional[float], pts: Optional[float], font_pt: float) -> bool:
    if expected is None:
        return not chars and not pts
    if expected.is_chars:
        if chars is not None:
            return abs(chars - expected.value) <= 0.05
        return abs((pts or 0) - expected.value * font_pt) <= 0.6
    if pts is not None:
        return abs(pts - expected.pt()) <= 0.6
    return abs((chars or 0) * font_pt - expected.pt()) <= 0.6


def _target(ctx: Context, block: Block, declaration: dict[str, str]) -> Optional[tuple[str, str]]:
    """``(style key, label)`` a paragraph has to follow, or None when it is not checked."""
    if block.role in ("body", "list_item") and block.in_appendix:
        return "appendix_body", "附录正文"
    if block.role in _ROLE_STYLE:
        return _ROLE_STYLE[block.role]
    if block.role == "discard":  # analyze discards these because build writes them again; their format still counts
        text = norm(block.text).lower()
        parts = ctx.profile.parts
        if text == norm(parts["toc"].title).lower():
            return "toc_title", "目录标题"
        if text in {norm(parts[k].title).lower() for k in ("abstract", "abstract_en", "figures", "tables", "symbols")}:
            return "heading_1", "部分标题"
        if norm(block.text) in declaration:
            return declaration[norm(block.text)], "声明页"
    return None


def check_format(ctx: Context) -> None:
    if not ctx.has_roles:
        return
    declaration, space_before = {}, {}
    for fragment in ctx.profile.declaration.fragments if ctx.profile.declaration else []:
        declaration[norm(fragment.text)] = _DECLARATION_STYLE[fragment.kind]
        if fragment.kind == "line":  # a signature line carries its own space above
            space_before[norm(fragment.text)] = fragment.space_before.pt()
    for pos, block in enumerate(ctx.blocks):
        if block.is_table:
            if block.role in ("table", "symbol_table"):
                _check_table_text(ctx, block)
            continue
        target = _target(ctx, block, declaration)
        if target is not None:
            previous = ctx.blocks[pos - 1] if pos else None
            _check_paragraph(ctx, block, target[0], target[1], previous, space_before.get(norm(block.text)))


def _check_paragraph(ctx: Context, block: Block, key: str, label: str, previous: Optional[Block],
                     space_before: Optional[float] = None) -> None:
    spec = ctx.profile.styles[key]
    fmt = ctx.resolver.paragraph_format(block.element)
    emit = _Emit(ctx, block)
    if "style_chain" in fmt.unresolved:
        emit.undetermined("样式继承链有环")
        return
    _paragraph_rules(ctx, block, key, spec, fmt, label, previous, emit, space_before)
    if _shaded(block.element.find(f"{W}pPr/{W}shd")):
        emit("format.shading", f"{label}有底纹，应为没有")
    _run_rules(ctx, block, block.element, spec, label, emit, {spec.size})


def _paragraph_rules(ctx, block, key, spec: StyleSpec, fmt: ParaFormat, label, previous, emit,
                     space_before: Optional[float] = None) -> None:
    unresolved = fmt.unresolved
    if "align" in unresolved:
        emit.undetermined("对齐方式")
    elif fmt.align != _JC[spec.align]:
        emit("format.align", f"{label}对齐方式是{_ALIGN_NAME.get(fmt.align, fmt.align)}，应为{_ALIGN_NAME[_JC[spec.align]]}")
    if "line" in unresolved:
        emit.undetermined("行距")
    else:
        has_math = next(block.element.iter(M + "oMath"), None) is not None
        if spec.line == "single":
            ok = fmt.line_rule == "auto" and fmt.line == 240
            want = "单倍行距"
        else:
            twips = round(spec.line.pt() * 20)
            ok = abs(fmt.line - twips) <= 1 and (
                fmt.line_rule == "exact" or (has_math and key in ("body", "appendix_body") and fmt.line_rule == "atLeast"))
            want = f"固定值 {spec.line.pt():g} 磅"
        if not ok:
            emit("format.line", f"{label}行距是{_line_text(fmt.line_rule, fmt.line)}，应为{want}")
    before = [spec.before.pt() if space_before is None else space_before]
    if previous is not None and previous.is_table and key in ("body", "appendix_body"):
        before.append(ctx.profile.table.space_after.pt())  # the text after a table keeps a blank line
    for prop, name, actual, allowed in (("before", "段前", fmt.before_pt, before), ("after", "段后", fmt.after_pt, [spec.after.pt()])):
        if prop in unresolved:
            emit.undetermined(name)
        elif not any(abs(actual - a) <= 0.5 for a in allowed):
            emit(f"format.{prop}", f"{label}{name}是 {actual:g} 磅，应为 {allowed[0]:g} 磅")
    if "indent" in unresolved:
        emit.undetermined("缩进")
    elif key == "reference":
        _reference_indent(ctx, block, fmt, emit)
    else:
        if not _same_indent(spec.first_line, fmt.first_chars, fmt.first_pt, spec.size):
            emit("format.first_line", f"{label}首行缩进是{_actual_indent(fmt.first_chars, fmt.first_pt)}，应为{_length_text(spec.first_line)}")
        if not _same_indent(spec.left_indent, fmt.left_chars, fmt.left_pt, spec.size):
            emit("format.left_indent", f"{label}左缩进是{_actual_indent(fmt.left_chars, fmt.left_pt)}，应为{_length_text(spec.left_indent)}")


def _reference_indent(ctx: Context, block: Block, fmt: ParaFormat, emit) -> None:
    match = pat.REFERENCE_LABEL_RE.match(block.text)
    if not match:
        emit("format.reference_label", "参考文献条目没有 [n] 编号")
        return
    n = int(match.group(1))
    want = ctx.profile.references.tiers[ctx.profile.references.tier_index(n)].indent.pt()
    if fmt.left_pt is None or fmt.first_pt is None or abs(fmt.left_pt - want) > 0.6 or abs(fmt.first_pt + want) > 0.6:
        emit("format.hanging", f"参考文献条目 [{n}] 的悬挂缩进不对，应为 {want / _CM:.2f} 厘米")
    if not re.match(r"\s*\[\d+\]\t", block.text):
        emit("format.reference_tab", "参考文献条目的编号后面应该是制表符，不是空格")


def _shaded(shd) -> bool:
    """A ``w:shd`` that paints something (a fill other than automatic or white)."""
    return shd is not None and shd.get(W + "val") != "nil" and (shd.get(W + "fill") or "auto").lower() not in ("auto", "ffffff")


def _run_rules(ctx: Context, block: Block, paragraph, spec: StyleSpec, label: str, emit, sizes_ok: set) -> set:
    """What the template keeps of a run, and nothing else: the two fonts, the size, no bold, no underline, no strike,
    no colour, no highlight, no shading, no character style. Returns the sizes found.

    The program's own red is not reported here: the red of a placeholder is the job of the placeholder check, and a
    red LaTeX formula that could not be converted is listed for a person ("manual.latex_formula").
    """
    profile = ctx.profile
    fonts = profile.fonts
    cjk = fonts.cjk_heading if spec.font == "heading" else fonts.cjk_body
    allowed_styles = {HYPERLINK_ID} | {STYLE_IDS[k] for k, v in profile.styles.items() if v.kind == "character"}
    sizes, total, italic, latex = set(), 0, 0, False
    for run in runs_of(paragraph):
        text = "".join(t.text or "" for t in run.iter(W + "t"))
        if not text.strip():
            continue
        fmt = ctx.resolver.run_format(run, paragraph)
        un = fmt.unresolved
        if "style_chain" in un:
            emit.undetermined("样式继承链有环")
            continue
        total += len(text)
        italic += len(text) if fmt.italic else 0
        if _CJK.search(text):
            if fmt.east_asia is None or "font" in un:
                emit.undetermined("中文字体")
            elif not same_font(fmt.east_asia, cjk):
                emit("format.font_cjk", f"{label}的中文字体是{fmt.east_asia}，应为{cjk}")
        if _LATIN.search(text):
            for actual in (fmt.ascii, fmt.hansi):
                if actual is None or "font" in un:
                    emit.undetermined("西文字体")
                elif not same_font(actual, fonts.latin):
                    emit("format.font_latin", f"{label}的西文字体是{actual}，应为{fonts.latin}")
        if fmt.size_pt is None or "size" in un:
            emit.undetermined("字号")
        else:
            sizes.add(fmt.size_pt)
            if not any(abs(fmt.size_pt - ok) < 0.01 for ok in sizes_ok):
                emit("format.size", f"{label}字号是{size_name(fmt.size_pt)}，应为{' 或 '.join(size_name(s) for s in sorted(sizes_ok, reverse=True))}")
        lead = text.strip()  # the bold "关键词：" or "Keywords:" in front of the keywords
        is_label = block.role in ("keywords", "keywords_en") and len(lead) <= 12 and bool(
            pat.KEYWORDS_RE.match(lead) or pat.KEYWORDS_EN_RE.match(lead))
        if fmt.bold is None:
            emit.undetermined("加粗")
        elif fmt.bold and not spec.bold and not is_label:
            emit("format.bold", f"{label}里有加粗文字，应为不加粗")
        elif spec.bold and not fmt.bold:
            emit("format.bold", f"{label}应为加粗")
        if fmt.strike is None:
            emit.undetermined("删除线")
        elif fmt.strike:
            emit("format.strike", f"{label}里有删除线，应为没有")
        if fmt.underline and "underline" not in un:
            emit("format.underline", f"{label}里有下划线，应为没有")
        if fmt.highlight and "highlight" not in un:
            emit("format.highlight", f"{label}里有荧光笔标记，应为没有")
        if fmt.shaded and "shading" not in un:
            emit("format.shading", f"{label}里的文字有底纹，应为没有")
        color = (fmt.color or "auto").upper()
        if color not in ("AUTO", "000000") and "color" not in un:
            if color == PLACEHOLDER_COLOR and contains_placeholder(text):
                pass  # the red of a placeholder: the placeholder check reports it
            elif color == _LATEX_RED and lead.startswith("$"):
                latex = True
            else:
                emit("format.color", f"{label}里的文字有颜色 {color}，应为自动（黑色）")
        if fmt.char_style is not None and fmt.char_style not in allowed_styles:
            emit("format.char_style", f"{label}里的文字用了字符样式「{fmt.char_style}」，字符样式要清掉")
    if latex:
        ctx.report.add(MANUAL, "manual.latex_formula", "这里有程序没有转成公式的 LaTeX 原文（红字），要在 WPS 里手动输入", block.where)
    if total and italic == total:
        ctx.report.add(WARNING, "format.italic", f"{label}整段是斜体（只有物理量符号才用局部斜体）", block.where)
    return sizes


def _check_table_text(ctx: Context, block: Block) -> None:
    """Cell text: the fonts, 五号 or 小五 (the same size in the whole table), single line spacing, no shading.

    A conditional table style makes only the properties it sets unresolved; everything else is checked as usual.
    """
    spec = ctx.profile.styles["table_text"]
    allowed = {spec.size, FONT_SIZE_PT["小五"]}
    emit = _Emit(ctx, block)
    sizes: set = set()
    if _shaded(block.element.find(f"{W}tblPr/{W}shd")) or any(_shaded(c) for c in block.element.iter(W + "shd")):
        emit("format.shading", "表格里有底纹，应为没有")
    for paragraph in block.paragraphs():
        fmt = ctx.resolver.paragraph_format(paragraph)
        if "style_chain" in fmt.unresolved:
            emit.undetermined("样式继承链有环")
            continue
        if "line" in fmt.unresolved:
            emit.undetermined("行距")
        elif fmt.line_rule != "auto" or fmt.line != 240:
            emit("format.line", f"表内文字行距是{_line_text(fmt.line_rule, fmt.line)}，应为单倍行距")
        sizes |= _run_rules(ctx, block, paragraph, spec, "表内文字", emit, allowed)
    if len(sizes) > 1:
        ctx.report.add(WARNING, "format.table_size_mixed", "同一张表内的字号不统一", block.where)
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/check/test_rules_format.py -q`
Expected: PASS，输出含 `20 passed`

- [ ] **Step 5: 提交**

提交：

```bash
git add src/thesis_format/check/rules_format.py tests/check
git commit -q -m "feat(check): compare paragraph and run formats with the profile" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 5: 三线表、页面设置、页眉页脚页码

**Files:**
- Create: `src/thesis_format/check/rules_tables.py`
- Create: `src/thesis_format/check/rules_page.py`
- Test: `tests/check/test_rules_tables.py`
- Test: `tests/check/test_rules_page.py`

三线表：按「单元格边框，没有就用表格边框（含表格样式里的）」算出每条横线的粗细，要求顶线、底线、表头线（表头最后一行下面，行数用 P3 的 `header_row_count`）的粗细等于配置，别的横线和所有竖线都不能有，并提醒表头行没设跨页重复。页面：每一节的纸张、页边距、装订线、页眉页脚距离，页眉左侧文字、页脚的 PAGE 域，页码格式和起始值（第一章所在的节之前用前置部分格式，之后用正文格式）。章名过长放进「需人工核对」。

- [ ] **Step 1: 写失败的测试**

写入 `tests/check/test_rules_tables.py`：

```python
from docx.oxml.ns import qn

from check_helpers import block
from thesis_format.check.report import WARNING
from thesis_format.check.rules_tables import check_tables

GRID = """
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:tblPr><w:tblBorders>
<w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/>
<w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/>
</w:tblBorders></w:tblPr></w:style>
"""
FANCY = """
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="table" w:styleId="Fancy"><w:name w:val="Fancy"/>
<w:tblStylePr w:type="firstRow"><w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="8"/></w:tcBorders></w:tcPr></w:tblStylePr></w:style>
"""


def table(style: str) -> str:
    cell = "<w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc>"
    row = f"<w:tr>{cell}{cell}</w:tr>"
    return (f'<w:tbl><w:tblPr><w:tblStyle w:val="{style}"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/>'
            f'<w:gridCol w:w="2000"/></w:tblGrid>{row}{row}{row}</w:tbl>')


def rows_of(doc, index):
    return block(doc, index).findall(qn("w:tr"))


def edge(row, side):
    return [c.find(qn("w:tcPr")).find(qn("w:tcBorders")).find(qn(f"w:{side}")) for c in row.findall(qn("w:tc"))]


def test_the_built_sample_has_correct_rules(docx_path, apply_rule):
    report = apply_rule(docx_path, check_tables)
    assert report.findings == [] and report.undetermined == {}


def test_a_vertical_line(edited, apply_rule):
    def change(doc):
        left = edge(rows_of(doc, 52)[1], "left")[0]
        left.set(qn("w:val"), "single")
        left.set(qn("w:sz"), "4")

    assert apply_rule(edited(change), check_tables).codes() == ["table.vertical"]


def test_top_rule_header_rule_and_inner_rule(edited, apply_rule):
    def change(doc):
        for e in edge(rows_of(doc, 52)[0], "top"):  # 1.5 pt -> 0.75 pt
            e.set(qn("w:sz"), "6")
        for e in edge(rows_of(doc, 52)[1], "top"):  # the header rule is under row 1: 0.75 pt -> 2.25 pt
            e.set(qn("w:sz"), "18")
        for e in edge(rows_of(doc, 52)[2], "bottom"):  # a rule inside the body
            e.set(qn("w:val"), "single")
            e.set(qn("w:sz"), "4")

    report = apply_rule(edited(change), check_tables)
    assert sorted(report.codes()) == ["table.header_rule", "table.inner_rule", "table.top_rule"]
    assert "顶线是 0.75 磅，应为 1.5 磅" in " ".join(f.message for f in report.findings)


def test_header_rows_should_repeat_across_pages(edited, apply_rule):
    def change(doc):
        row = rows_of(doc, 52)[0]
        row.find(qn("w:trPr")).remove(row.find(qn("w:trPr")).find(qn("w:tblHeader")))

    report = apply_rule(edited(change), check_tables)
    assert report.codes() == [] and report.codes(WARNING) == ["table.header_repeat"]


def test_borders_of_a_table_style_count(doc_with, apply_rule, tmp_path):
    doc = doc_with(GRID, table("Grid"))
    path = tmp_path / "grid.docx"
    doc.save(str(path))
    codes = apply_rule(path, check_tables).codes()
    assert "table.vertical" in codes and "table.top_rule" in codes and "table.bottom_rule" in codes


def merged_table(style: str = "") -> str:
    """The shape the build writes for a first column that merges downwards: every cell of a merged block carries the
    top rule of the block's first row and the bottom rule of its last row."""

    def cell(top, bottom, merge="", text="x"):
        edges = "".join(f'<w:{side} w:val="{"single" if sz else "nil"}"' + (f' w:sz="{sz}"' if sz else "") + "/>"
                        for side, sz in (("top", top), ("left", 0), ("bottom", bottom), ("right", 0)))
        return (f'<w:tc><w:tcPr>{merge}<w:tcBorders>{edges}</w:tcBorders></w:tcPr>'
                f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>')

    restart, cont = '<w:vMerge w:val="restart"/>', "<w:vMerge/>"
    rows = [
        ('<w:trPr><w:tblHeader/></w:trPr>', [cell(12, 6), cell(12, 6)]),
        ("", [cell(6, 0, restart, "A"), cell(6, 0)]),
        ("", [cell(6, 0, cont, ""), cell(0, 0)]),  # the continuation carries the top of its block, 6
        ("", [cell(0, 12, restart, "B"), cell(0, 0)]),
        ("", [cell(0, 12, cont, ""), cell(0, 12)]),
    ]
    body = "".join(f"<w:tr>{pr}{''.join(cells)}</w:tr>" for pr, cells in rows)
    props = f'<w:tblStyle w:val="{style}"/>' if style else ""
    return f'<w:tbl><w:tblPr>{props}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>{body}</w:tbl>'


def test_no_line_is_seen_inside_a_vertically_merged_cell(doc_with, apply_rule, tmp_path):
    doc = doc_with("", merged_table())
    path = tmp_path / "merged.docx"
    doc.save(str(path))
    assert apply_rule(path, check_tables).findings == []


def test_direct_borders_are_checked_even_when_the_table_style_is_conditional(doc_with, apply_rule, tmp_path):
    path = tmp_path / "direct.docx"
    doc_with(FANCY, merged_table("Fancy")).save(str(path))
    report = apply_rule(path, check_tables)
    assert report.findings == [] and report.undetermined == {}  # every edge is written on the cells: nothing is open

    bad = tmp_path / "bad.docx"
    doc = doc_with(FANCY, merged_table("Fancy"))
    for top in doc.element.body.find(qn("w:tbl")).find(qn("w:tr")).iter(qn("w:top")):
        top.set(qn("w:sz"), "6")  # the top rule 1.5 pt -> 0.75 pt
    doc.save(str(bad))
    assert apply_rule(bad, check_tables).codes() == ["table.top_rule"]


def test_conditional_table_style_is_undetermined_not_an_error(doc_with, apply_rule, tmp_path):
    doc = doc_with(FANCY, table("Fancy"))
    path = tmp_path / "fancy.docx"
    doc.save(str(path))
    report = apply_rule(path, check_tables)
    assert report.codes() == [] and "表格条件样式（边框）" in report.undetermined  # only the header repeat warning is left
    assert report.codes("warning") == ["table.header_repeat"]
```

写入 `tests/check/test_rules_page.py`：

```python
from docx.enum.section import WD_SECTION
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm

from thesis_format.check.report import MANUAL
from thesis_format.check.rules_page import check_page


def test_the_built_sample_has_correct_pages(docx_path, apply_rule):
    report = apply_rule(docx_path, check_page)
    assert report.findings == [] and report.undetermined == {}


def test_margin(edited, apply_rule):
    def change(doc):
        doc.sections[2].left_margin = Mm(20)

    report = apply_rule(edited(change), check_page)
    assert report.codes() == ["page.margin"]
    assert report.of("error")[0].message == "左边距是 20.0 mm，应为 25.0 mm"
    assert report.of("error")[0].where == "第 3 节"


def test_header_text_and_footer_page_field(edited, apply_rule):
    def change(doc):
        doc.sections[3].header.paragraphs[0].text = "别的页眉\t图清单"  # the right part is right for this section, the left part is not
        doc.sections[4].footer.paragraphs[0].text = ""

    assert sorted(apply_rule(edited(change), check_page).codes()) == ["page.header_text", "page.number_missing"]


def test_page_number_format_and_restart(edited, apply_rule):
    def change(doc):
        doc.sections[1]._sectPr.find(qn("w:pgNumType")).set(qn("w:fmt"), "decimal")  # a front section
        pg = doc.sections[7]._sectPr.find(qn("w:pgNumType"))  # chapter 2: its numbers should continue
        pg.set(qn("w:start"), "1")

    assert sorted(apply_rule(edited(change), check_page).codes()) == ["page.number_format", "page.number_restart"]


def test_a_long_chapter_name_is_listed_for_a_person(docx_path, apply_rule):
    def short_limit(ctx):  # the sample's chapter names are short: lower the limit instead of inventing a long title
        ctx.profile = ctx.profile.model_copy(update={"header": ctx.profile.header.model_copy(update={"max_right_chars": 4})})
        check_page(ctx)

    report = apply_rule(docx_path, short_limit)
    assert report.codes() == [] and set(report.codes(MANUAL)) == {"manual.long_header"}
    assert "超过 4 个字" in report.of(MANUAL)[0].message


def header_paragraph(doc, n):
    return doc.sections[n].header.paragraphs[0]._p


def test_the_right_part_of_the_header_is_the_name_of_its_part(edited, apply_rule):
    def change(doc):
        doc.sections[8].header.paragraphs[0].text = "北京印刷学院硕士学位论文\t别的章名"

    report = apply_rule(edited(change), check_page)
    assert report.codes() == ["page.header_right_text"]
    assert report.of("error")[0].message == "页眉右侧是「别的章名」，应为「实验与分析」"
    assert report.of("error")[0].where == "第 9 节"


def test_header_border_and_tab_stops(edited, apply_rule):
    def no_border(doc):
        header_paragraph(doc, 4).find(qn("w:pPr")).append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="nil"/></w:pBdr>'))

    def no_right_tab(doc):
        header_paragraph(doc, 5).find(qn("w:pPr")).append(
            parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="clear" w:pos="8504"/></w:tabs>'))

    def extra_tab(doc):
        header_paragraph(doc, 6).find(qn("w:pPr")).append(
            parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="center" w:pos="4252"/></w:tabs>'))

    assert apply_rule(edited(no_border), check_page).codes() == ["page.header_border"]
    assert apply_rule(edited(no_right_tab), check_page).codes() == ["page.header_tab"]
    assert apply_rule(edited(extra_tab), check_page).codes() == ["page.header_tab"]


def test_every_section_has_its_own_header_and_a_next_page_break(edited, apply_rule):
    def linked(doc):
        for ref in doc.sections[2]._sectPr.findall(qn("w:headerReference")):
            ref.getparent().remove(ref)

    def continuous(doc):
        doc.sections[3].start_type = WD_SECTION.CONTINUOUS

    report = apply_rule(edited(linked), check_page)
    assert report.codes() == ["page.header_linked"] and report.of("error")[0].where == "第 3 节"
    report = apply_rule(edited(continuous), check_page)
    assert report.codes() == ["page.section_type"] and report.of("error")[0].where == "第 4 节"
```

Run: `uv run pytest tests/check/test_rules_tables.py tests/check/test_rules_page.py -q`
Expected: FAIL，输出含 `No module named 'thesis_format.check.rules_tables'`

- [ ] **Step 2: 写三线表的实现**

写入 `src/thesis_format/check/rules_tables.py`：

```python
"""Three-line table check (spec 3.2 and 7): top, header and bottom rule, no other line."""
from __future__ import annotations

from typing import Optional

from thesis_format.analyze.docx_reader import W
from thesis_format.build.docx_blocks import header_row_count, marked_header_rows
from thesis_format.check.context import Block, Context
from thesis_format.check.report import ERROR, WARNING
from thesis_format.check.resolve import Edge

_TABLE_SIDE = {"top": ("top", "insideH"), "bottom": ("bottom", "insideH"), "left": ("left", "insideV"),
               "right": ("right", "insideV")}
_TOLERANCE = 1  # in 1/8 pt


def _weight(edge: Optional[Edge]) -> Optional[int]:
    """Line weight in 1/8 pt; 0 for no line (a line without ``w:sz`` has Word's default of 4); None when not known."""
    if edge is None:
        return None
    value, size = edge
    return 0 if value in ("nil", "none", "") else (size or 4)


def _continues(tc) -> bool:
    """A cell that continues the vertical merge of the cell above it."""
    merge = tc.find(f"{W}tcPr/{W}vMerge")
    return merge is not None and merge.get(W + "val", "continue") != "restart"


def _boundary(cells, edge, b: int) -> Optional[int]:
    """Weight of the horizontal line above row ``b``; None when the borders of this boundary are not known (a
    conditional table style may set them) and nothing known shows a line. Inside a vertically merged cell there is no
    line, whatever the borders of its continuation cells say (the build writes the border of the whole block on each
    of them)."""
    n = len(cells)
    found = []
    if b < n:
        found += [_weight(edge(b, c, "top")) for c, tc in enumerate(cells[b]) if not _continues(tc)]
    if b > 0:
        below = cells[b] if b < n else []
        found += [_weight(edge(b - 1, c, "bottom")) for c in range(len(cells[b - 1]))
                  if not (c < len(below) and _continues(below[c]))]
    known = [w for w in found if w is not None]
    if len(known) < len(found) and not any(known):
        return None
    return max(known, default=0)


def check_tables(ctx: Context) -> None:
    if not ctx.has_roles:
        return
    for block in ctx.blocks:
        if block.is_table and block.role in ("table", "symbol_table"):
            _check_table(ctx, block)


def _check_table(ctx: Context, block: Block) -> None:
    cfg = ctx.profile.table
    tbl = block.element
    direct, styled, conditional = ctx.resolver.table_borders(tbl)
    cells = [row.findall(W + "tc") for row in tbl.findall(W + "tr")]
    n = len(cells)

    def edge(row: int, col: int, side: str) -> Optional[Edge]:
        """The border of one side of a cell: the cell's own, else the table's own, else (when the table style has no
        conditional part that could change it) the table style's; None when it is not known."""
        node = cells[row][col].find(f"{W}tcPr/{W}tcBorders/{W}{side}")
        if node is not None:
            return node.get(W + "val", "nil"), int(node.get(W + "sz") or 0)
        outer, inner = _TABLE_SIDE[side]
        at_edge = {"top": row == 0, "bottom": row == n - 1, "left": col == 0, "right": col == len(cells[row]) - 1}[side]
        key = outer if at_edge else inner
        if key in direct:
            return direct[key]
        return None if conditional else styled.get(key, ("nil", 0))

    def add(code: str, message: str) -> None:
        ctx.report.add(ERROR, code, message, block.where)

    if any(_weight(edge(r, c, side)) for r in range(n) for c in range(len(cells[r])) for side in ("left", "right")):  # None: no line
        add("table.vertical", "三线表不应有竖线（左右边线和列间竖线都不要）")
    lines = [_boundary(cells, edge, b) for b in range(n + 1)]  # weight of the boundary above row b (b = n: under the last row)
    header = min(header_row_count(tbl), n - 1) if n > 1 else None
    wanted = {0: ("top_rule", "顶线", cfg.top_rule.pt()), n: ("bottom_rule", "底线", cfg.bottom_rule.pt())}
    if header is not None:
        wanted[header] = ("header_rule", "表头线", cfg.header_rule.pt())
    for b, (code, name, pt) in wanted.items():
        if lines[b] is None:
            ctx.report.mark_undetermined("表格条件样式（边框）")
        elif abs(lines[b] - round(pt * 8)) > _TOLERANCE:
            have = "没有" if lines[b] == 0 else f"是 {lines[b] / 8:g} 磅"
            add(f"table.{code}", f"三线表{name}{have}，应为 {pt:g} 磅")
    extra = [b for b in range(1, n) if b not in wanted and lines[b]]  # None counts as no line
    if extra:
        add("table.inner_rule", "三线表的表头线以外，表体里还有横线")
    if n >= 3 and marked_header_rows(tbl) == 0:
        ctx.report.add(WARNING, "table.header_repeat", "表头行没有设为跨页重复（w:tblHeader）", block.where)
```

- [ ] **Step 3: 写页面检查的实现**

写入 `src/thesis_format/check/rules_page.py`：

```python
"""Page set-up, headers, footers and page numbers of every section (spec 3.2, 7)."""
from __future__ import annotations

from typing import Optional

from docx.oxml.ns import qn

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_reader import field_kinds, norm
from thesis_format.check.context import Context
from thesis_format.check.report import ERROR, MANUAL

_FORMAT_NAME = {"upperRoman": "大写罗马数字", "lowerRoman": "小写罗马数字", "decimal": "阿拉伯数字"}
_TOLERANCE_MM = 0.5
_TOLERANCE_TWIPS = 20


def _defined(sections, i: int, kind: str):
    """The footer a section really shows: its own, else the nearest one before it."""
    for j in range(i, -1, -1):
        part = getattr(sections[j], kind)
        if not part.is_linked_to_previous:
            return part
    return None


def expected_header_texts(ctx: Context) -> dict[int, str]:
    """Section number -> what the right-hand header text of that section has to be, from the first block of the
    section that names its part: a part title, a chapter title (without "第N章"), the conclusion, the references,
    the acknowledgement, an appendix (its title). Same rule as ``part_header`` of the build. Sections without
    such a block are not in the result."""
    if not ctx.has_roles:
        return {}
    profile = ctx.profile
    parts = profile.parts
    titles = {norm(parts[k].title).lower(): k for k in ("abstract", "abstract_en", "toc", "figures", "tables", "symbols")}
    declaration = {norm(f.text).lower() for f in (profile.declaration.fragments if profile.declaration else [])
                   if f.kind == "title"}
    wanted: dict[int, str] = {}
    for pos, block in enumerate(ctx.blocks):
        if block.section in wanted or block.is_table:
            continue
        key, text = norm(block.text).lower(), None
        if block.role in ("discard", "heading_1") and key in titles:
            text = profile.part_header(titles[key])
        elif block.role == "discard" and key in declaration:
            text = profile.part_header("declaration")
        elif block.role == "heading_1" and pat.CHAPTER_RE.match(block.text.strip()):
            text = pat.strip_heading_number(block.text, 1)[1].strip()
        elif block.role in ("conclusion", "references_heading", "acknowledgement"):
            text = profile.part_header({"references_heading": "references"}.get(block.role, block.role))
        elif block.role == "appendix_heading":
            found = pat.APPENDIX_RE.match(block.text.strip())
            rest = found.group(2).strip() if found else ""
            following = ctx.blocks[pos + 1] if pos + 1 < len(ctx.blocks) else None
            if not rest and following is not None and following.role == "appendix_title":
                rest = following.text.strip()  # "附录A" stands alone, the title is the next line
            text = rest or block.text.strip()
        if text is not None:
            wanted[block.section] = text
    return wanted


def check_page(ctx: Context) -> None:
    sections = ctx.doc.sections
    page = ctx.profile.page
    first_chapter: Optional[int] = None
    if ctx.has_roles:
        first_chapter = next((b.section for b in ctx.blocks
                              if b.role == "heading_1" and pat.CHAPTER_RE.match(b.text.strip())), None)
    if first_chapter is None:
        ctx.report.mark_undetermined("页码格式（找不到第一章所在的节）")
    expected = expected_header_texts(ctx)
    for n, section in enumerate(sections, start=1):
        where = f"第 {n} 节"
        measures = (
            ("纸张宽度", "page.size", section.page_width, page.width), ("纸张高度", "page.size", section.page_height, page.height),
            ("上边距", "page.margin", section.top_margin, page.margin_top), ("下边距", "page.margin", section.bottom_margin, page.margin_bottom),
            ("左边距", "page.margin", section.left_margin, page.margin_left), ("右边距", "page.margin", section.right_margin, page.margin_right),
            ("装订线", "page.margin", section.gutter, page.gutter), ("页眉距", "page.margin", section.header_distance, page.header_distance),
            ("页脚距", "page.margin", section.footer_distance, page.footer_distance),
        )
        for name, code, actual, wanted in measures:
            if actual is None:
                ctx.report.mark_undetermined(name)
            elif abs(actual.mm - wanted.mm()) > _TOLERANCE_MM:
                ctx.report.add(ERROR, code, f"{name}是 {actual.mm:.1f} mm，应为 {wanted.mm():.1f} mm", where)
        kind = section._sectPr.find(qn("w:type"))
        section_type = kind.get(qn("w:val")) if kind is not None else "nextPage"  # the default of the schema
        if section_type != "nextPage":
            ctx.report.add(ERROR, "page.section_type", f"分节符的类型是 {section_type}，应为下一页（nextPage）", where)
        _check_header(ctx, section, where, expected.get(n))
        footer = _defined(sections, n - 1, "footer")
        if footer is None or not any("PAGE" in field_kinds(p._p) for p in footer.paragraphs):
            ctx.report.add(ERROR, "page.number_missing", "页脚里没有页码（PAGE 域）", where)
        if first_chapter is not None:
            _check_number(ctx, section, n, first_chapter, where)


def _check_header(ctx: Context, section, where: str, expected: Optional[str]) -> None:
    """Own header, left text, right text, a bottom border and one right tab stop at the right edge of the text."""
    cfg = ctx.profile.header
    if section.header.is_linked_to_previous:
        ctx.report.add(ERROR, "page.header_linked", "这一节没有自己的页眉（没有 headerReference，会沿用前一节），每一节要写自己的页眉", where)
        return
    paragraphs = [p for p in section.header.paragraphs if p.text.strip()]
    if not paragraphs:
        ctx.report.add(ERROR, "page.header_missing", f"没有页眉（应为「{cfg.left_text}」加右侧章名）", where)
        return
    left, _, right = paragraphs[0].text.partition("\t")
    if left.strip() != cfg.left_text:
        ctx.report.add(ERROR, "page.header_text", f"页眉左侧不是「{cfg.left_text}」", where)
    right = right.strip()
    if not right:
        ctx.report.add(ERROR, "page.header_right", "页眉右侧没有写章名", where)
    else:
        if expected is not None and norm(right) != norm(expected):
            ctx.report.add(ERROR, "page.header_right_text", f"页眉右侧是「{right}」，应为「{expected}」", where)
        if len(right) > cfg.max_right_chars:
            ctx.report.add(MANUAL, "manual.long_header",
                           f"页眉右侧「{right}」有 {len(right)} 个字，超过 {cfg.max_right_chars} 个字，一行可能放不下", where)
    fmt = ctx.resolver.paragraph_format(paragraphs[0]._p)
    border = fmt.border_bottom
    if border is None or border[0] in ("nil", "none") or abs(border[1] - round(cfg.border.pt() * 8)) > 1:
        ctx.report.add(ERROR, "page.header_border", f"页眉下面没有 {cfg.border.pt():g} 磅的下边框", where)
    want = cfg.right_tab.twips()
    right_tab = [pos for pos, kind in fmt.tabs.items() if kind == "right" and abs(pos - want) <= _TOLERANCE_TWIPS]
    if not right_tab:
        ctx.report.add(ERROR, "page.header_tab", f"页眉里没有对齐到版心右边界（{cfg.right_tab.mm():g} mm）的右对齐制表位", where)
    elif len(fmt.tabs) > len(right_tab):
        ctx.report.add(ERROR, "page.header_tab", "页眉里还有别的制表位（比如样式带来的居中制表位），右侧文字会跑偏", where)


def _check_number(ctx: Context, section, n: int, first_chapter: int, where: str) -> None:
    pg = section._sectPr.find(qn("w:pgNumType"))
    fmt = pg.get(qn("w:fmt")) if pg is not None and pg.get(qn("w:fmt")) else "decimal"
    start = pg.get(qn("w:start")) if pg is not None else None
    numbers = ctx.profile.page_numbers
    wanted = numbers.front_format if n < first_chapter else numbers.body_format
    if fmt != wanted:
        ctx.report.add(ERROR, "page.number_format", f"页码格式是{_FORMAT_NAME.get(fmt, fmt)}，应为{_FORMAT_NAME[wanted]}", where)
    if n == first_chapter and start != "1":
        ctx.report.add(ERROR, "page.number_start", "第一章所在的节的页码没有从 1 开始", where)
    elif n == 1 and n != first_chapter and start not in (None, "1"):
        ctx.report.add(ERROR, "page.number_start", "第一节的页码没有从 I 开始", where)
    elif n not in (1, first_chapter) and start is not None:
        ctx.report.add(ERROR, "page.number_restart", "这一节重新起始了页码，应该接着上一节编号", where)
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/check/test_rules_tables.py tests/check/test_rules_page.py -q`
Expected: PASS，输出含 `16 passed`

- [ ] **Step 5: 提交**

提交：

```bash
git add src/thesis_format/check tests/check
git commit -q -m "feat(check): three-line table rules, page set-up, headers, footers and page numbers" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 6: 引用检查

**Files:**
- Modify: `src/thesis_format/layout/citations.py`（加两个公开函数）
- Modify: `tests/check/check_helpers.py`（加三个修改函数）
- Create: `src/thesis_format/check/rules_citations.py`
- Test: `tests/check/test_rules_citations.py`

规则（设计 §8）：每篇文献第一次被引用的顺序必须连续递增（允许重复引用）；被引用但不在列表里、在列表里但没被引用、编号超出文献条数，都报错；标题里的引用报错（表题里的允许）；引用没设上标报错。「第一次被引用」按文档顺序数正文、列表、图表题、表格单元格和脚注里的引用标注，不数标题、参考文献列表本身和目录。

跳号只报一次：第一次出现的编号比「前面出现过的最大编号 + 1」还大，报跳号，之后以这个编号为新的最大值继续；比最大编号小但还没出现过的，报「晚于」。

- [ ] **Step 1: 写失败的测试**

在 `src/thesis_format/layout/citations.py` 中，把：

```python
_DASH = "-–—~～"
```

替换为（加上全角连字符「－」和横线「―」，写成 [1－3] 的人不少）：

```python
_DASH = "-–—―－~～"
```

在 `src/thesis_format/layout/citations.py` 中，把：

```python
def split_citations(text: str) -> list[tuple[str, bool]]:
```

替换为：

```python
def citation_numbers(mark: str) -> list[int]:
    """The reference numbers a citation mark names, in order: ``[1,3-5]`` -> [1, 3, 4, 5].

    A reversed range names nothing (see :func:`is_reversed_range`); the page numbers after ``]`` are not numbers of references.
    """
    numbers: list[int] = []
    for part in re.split(r"[,，]", mark[mark.index("[") + 1: mark.index("]")]):
        span = _RANGE_RE.fullmatch(part.strip())
        if span:
            low, high = int(span.group(1)), min(int(span.group(2)), int(span.group(1)) + 999)  # a mistyped [1-99999999] stays small
            numbers.extend(range(low, high + 1))
        elif part.strip().isdigit():
            numbers.append(int(part))
    return numbers


def is_reversed_range(mark: str) -> bool:
    """True when a range inside the brackets runs backwards, as in ``[3-1]``."""
    return _is_reversed(mark)


def split_citations(text: str) -> list[tuple[str, bool]]:
```

追加到 `tests/check/check_helpers.py` 末尾：

```python


def replace_text(doc, old: str, new: str, nth: int = 1) -> None:
    """Change the text of the ``nth`` ``w:t`` whose text is exactly ``old`` (document order, body only)."""
    seen = 0
    for t in doc.element.body.iter(qn("w:t")):
        if t.text == old:
            seen += 1
            if seen == nth:
                t.text = new
                return
    raise AssertionError(f"no run with the text {old!r}")


def set_run_xml(doc, text: str, xml: str) -> None:
    """Put a run property on the first run whose text is exactly ``text``."""
    for t in doc.element.body.iter(qn("w:t")):
        if t.text == text:
            run = t.getparent()
            rpr = run.find(qn("w:rPr"))
            if rpr is None:
                rpr = parse_xml(f'<w:rPr {nsdecls("w")}/>')
                run.insert(0, rpr)
            _put(rpr, xml)
            return
    raise AssertionError(f"no run with the text {text!r}")


def append_run(doc, index: int, text: str, superscript: bool = False, color: str | None = None) -> None:
    """Append a run at the end of a paragraph block."""
    props = ('<w:vertAlign w:val="superscript"/>' if superscript else "") + (f'<w:color w:val="{color}"/>' if color else "")
    rpr = f"<w:rPr>{props}</w:rPr>" if props else ""
    block(doc, index).append(parse_xml(f'<w:r {nsdecls("w")}>{rpr}<w:t>{text}</w:t></w:r>'))
```

写入 `tests/check/test_rules_citations.py`：

```python
from check_helpers import append_run, block, replace_text, set_run_xml
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from lxml import etree

from thesis_format.analyze.docx_reader import W
from thesis_format.check.report import ERROR
from thesis_format.check.rules_citations import check_citations
from thesis_format.layout.citations import CITATION_RE, citation_numbers, is_reversed_range


def test_citation_numbers():
    assert citation_numbers("[1,3-5]") == [1, 3, 4, 5]
    assert citation_numbers("[2，4–6]") == [2, 4, 5, 6]
    for dash in "-–—―－~～":  # hyphen, en dash, em dash, horizontal bar, full-width hyphen-minus, tilde, full-width tilde
        assert citation_numbers(f"[1{dash}3]") == [1, 2, 3], dash
        assert CITATION_RE.fullmatch(f"[1{dash}3]") and CITATION_RE.fullmatch(f"[1,3{dash}5]"), dash
    assert CITATION_RE.fullmatch("[1]15-19") and CITATION_RE.fullmatch("[1]15–19")  # the pages after the bracket
    assert citation_numbers("[1]15-19") == [1]
    assert is_reversed_range("[3-1]") and not is_reversed_range("[1-3]")


def test_the_built_sample_has_no_citation_finding(docx_path, apply_rule):
    assert apply_rule(docx_path, check_citations).findings == []


def test_a_reference_that_nobody_cites(edited, apply_rule):
    # the only citation of [12] is in a table cell; [11] was cited before, so nothing else changes
    report = apply_rule(edited(lambda d: replace_text(d, "[12]", "[11]")), check_citations)
    assert report.codes() == ["citation.uncited"]
    assert report.of(ERROR)[0].message == "参考文献 [12] 没有在正文里被引用"


def test_first_citation_order_has_no_gap(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "[2,3]", "[3]")), check_citations)
    assert sorted(report.codes()) == ["citation.order", "citation.uncited"]  # [3] jumps ahead, [2] is never cited
    assert "引用 [3] 跳号" in " ".join(f.message for f in report.of(ERROR))


def test_a_number_beyond_the_list(edited, apply_rule):
    report = apply_rule(edited(lambda d: append_run(d, 83, "[13]", superscript=True)), check_citations)
    assert report.codes() == ["citation.out_of_range"]
    assert report.of(ERROR)[0].message == "引用编号 [13] 超出文献条数（共 12 条）"


def test_a_citation_in_a_heading(edited, apply_rule):
    report = apply_rule(edited(lambda d: append_run(d, 22, "[1]", superscript=True)), check_citations)
    assert report.codes() == ["citation.in_heading"]


def test_a_citation_that_is_not_superscript(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_run_xml(d, "[8]", '<w:vertAlign w:val="baseline"/>')), check_citations)
    assert report.codes() == ["citation.not_superscript"]


def test_a_footnote_that_is_cited_twice_is_scanned_once(edited, apply_rule):
    def change(doc):
        part = next(p for p in doc.part.package.iter_parts() if str(p.partname) == "/word/footnotes.xml")
        root = etree.fromstring(part.blob)
        note = next(n for n in root.findall(W + "footnote") if n.get(W + "id") == "1")
        note.findall(W + "p")[-1].append(parse_xml(f'<w:r {nsdecls("w")}><w:t>[2]</w:t></w:r>'))  # not a superscript
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        reference = next(r for r in block(doc, 47).iter(qn("w:r")) if r.find(qn("w:footnoteReference")) is not None)
        block(doc, 55).append(etree.fromstring(etree.tostring(reference)))  # the same footnote again, further down

    report = apply_rule(edited(change), check_citations)
    assert report.codes() == ["citation.not_superscript"]
    assert report.of(ERROR)[0].where.startswith("第 47 块")


def test_reference_list_numbering_and_entries(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "[5]", "[6]")), check_citations)
    assert sorted(report.codes()) == ["citation.missing_entry", "reference.numbering"]
```

Run: `uv run pytest tests/check/test_rules_citations.py -q`
Expected: FAIL，输出含 `No module named 'thesis_format.check.rules_citations'`

- [ ] **Step 2: 写实现**

写入 `src/thesis_format/check/rules_citations.py`：

```python
"""Citation check (spec 8): order of first citation, text against list, headings, superscript."""
from __future__ import annotations

from typing import Iterator

from lxml import etree

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_reader import W, text_items
from thesis_format.check.context import Block, Context
from thesis_format.check.report import ERROR, WARNING
from thesis_format.layout.citations import CITATION_RE, citation_numbers, is_reversed_range

_HEADINGS = {"heading_1", "heading_2", "heading_3", "conclusion", "references_heading", "acknowledgement",
             "appendix_heading", "appendix_title"}
#: where a citation counts (a table caption may carry one, spec 3.2; the old contents list and the reference list do not count)
_SCANNED = {"body", "list_item", "abstract", "abstract_en", "figure_caption", "table_caption", "table", "symbol_table"}


def _paragraphs(ctx: Context, block: Block, scanned: set) -> Iterator[etree._Element]:
    """The paragraphs of a block, each followed by the footnotes it refers to (a footnote is scanned once, where it is
    first referred to: its citations count once and are reported once)."""
    for p in block.paragraphs():
        yield p
        for ref in p.iter(W + "footnoteReference"):
            note_id = ref.get(W + "id")
            if note_id not in scanned:
                scanned.add(note_id)
                yield from ctx.footnote_paragraphs(note_id)


def _marks(p: etree._Element) -> Iterator[tuple[str, list[etree._Element]]]:
    """Every citation mark of a paragraph with the runs that hold its characters."""
    pieces = text_items(p)
    text = "".join(t for _, t in pieces)
    owners = [node.getparent() for node, t in pieces for _ in t]
    for match in CITATION_RE.finditer(text):
        yield match.group(0), list(dict.fromkeys(owners[match.start():match.end()]))


def check_citations(ctx: Context) -> None:
    if not ctx.has_roles:
        return
    report = ctx.report
    cited: dict[int, str] = {}  # reference number -> where it is first cited
    biggest = 0
    scanned: set = set()  # ids of the footnotes already scanned
    for block in ctx.blocks:
        if block.role in _HEADINGS:
            for p in block.paragraphs():
                for match in CITATION_RE.finditer("".join(t for _, t in text_items(p))):
                    report.add(ERROR, "citation.in_heading", f"标题里不能有引用：{match.group(0)}", block.where)
            continue
        if block.role not in _SCANNED:
            continue
        for p in _paragraphs(ctx, block, scanned):
            for mark, runs in _marks(p):
                if is_reversed_range(mark):
                    report.add(ERROR, "citation.reversed_range", f"引用 {mark} 的范围写反了", block.where)
                    continue
                if not all(ctx.resolver.run_format(r, p).superscript for r in runs):
                    report.add(ERROR, "citation.not_superscript", f"引用 {mark} 没有设成上标", block.where)
                for n in citation_numbers(mark):
                    if n in cited:
                        continue
                    cited[n] = block.where
                    if n > biggest + 1:
                        report.add(ERROR, "citation.order",
                                   f"引用 [{n}] 跳号：前面引用到的最大编号是 [{biggest}]，应先引用 [{biggest + 1}]", block.where)
                    elif n < biggest:
                        report.add(ERROR, "citation.order",
                                   f"文献 [{n}] 第一次被引用的位置晚于 [{biggest}]，编号要按第一次出现的顺序递增", block.where)
                    biggest = max(biggest, n)
    _check_list(ctx, cited)


def _check_list(ctx: Context, cited: dict[int, str]) -> None:
    report = ctx.report
    entries = [b for b in ctx.blocks if b.role == "reference_item"]
    if not entries:
        if cited:
            report.add(WARNING, "citation.no_list", "没有找到参考文献列表，没法核对引用编号和文献条数")
        return
    labels = []
    for i, entry in enumerate(entries, start=1):
        match = pat.REFERENCE_LABEL_RE.match(entry.text)
        labels.append(int(match.group(1)) if match else None)
        if labels[-1] != i:
            shown = f"[{labels[-1]}]" if labels[-1] else "没有编号"
            report.add(ERROR, "reference.numbering", f"参考文献列表的编号不连续：第 {i} 条是{shown}", entry.where)
    listed = {n for n in labels if n}
    for n, where in cited.items():
        if n in listed:
            continue
        if n > len(entries):
            report.add(ERROR, "citation.out_of_range", f"引用编号 [{n}] 超出文献条数（共 {len(entries)} 条）", where)
        else:
            report.add(ERROR, "citation.missing_entry", f"引用了 [{n}]，参考文献列表里没有这一条", where)
    for entry, label in zip(entries, labels):
        if label and label not in cited:
            report.add(ERROR, "citation.uncited", f"参考文献 [{label}] 没有在正文里被引用", entry.where)
```

- [ ] **Step 3: 运行测试，确认通过**

Run: `uv run pytest tests/check/test_rules_citations.py -q`
Expected: PASS，输出含 `9 passed`

- [ ] **Step 4: 提交**

提交：

```bash
git add src/thesis_format/layout/citations.py src/thesis_format/check tests/check
git commit -q -m "feat(check): citation order, list and superscript checks" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 7: 图、表、公式的编号检查

**Files:**
- Create: `src/thesis_format/check/rules_numbering.py`
- Test: `tests/check/test_rules_numbering.py`

规则（设计 §8 和 §3.3 第 34 条）：编号格式从 `profile.numbering` 的格式串生成正则，不写死「图1-1」；图题、表题、公式编号要按章连续、不重复、不跳号，章号和所在的章（或附录）一致；正文里引用的编号（复用 P3 的 `REF_RE`）必须存在；每个图、表出现之前，正文里要有提到它的话，没有给警告。

公式只有一个时可以不编号；两个以上时，没编号的公式报错。编号写成半角括号的，报格式错误，但仍算「这个编号存在」，不再多报一条引用不存在。

- [ ] **Step 1: 写失败的测试**

写入 `tests/check/test_rules_numbering.py`：

```python
from check_helpers import replace_text
from thesis_format.check.report import ERROR, WARNING
from thesis_format.check.rules_numbering import check_numbering, label_regex


def test_label_regex_follows_the_profile_format():
    rx = label_regex("图{chapter}-{n}")
    match = rx.match("图A-12 标题")
    assert (match.group("chapter"), match.group("n")) == ("A", "12")
    assert rx.match("图1 标题") is None and rx.match("图3-1") is not None
    assert label_regex("（{chapter}-{n}）").search("式（2-1）").group(0) == "（2-1）"


def test_the_built_sample_has_no_numbering_finding(docx_path, apply_rule):
    assert apply_rule(docx_path, check_numbering).findings == []


def test_a_reference_to_a_missing_figure_and_the_missing_hint(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "图3-1", "图3-2")), check_numbering)
    assert report.codes() == ["numbering.missing_target"]
    assert report.of(ERROR)[0].message == "正文里引用了「图3-2」，文档里没有这个编号"
    assert report.codes(WARNING) == ["numbering.no_hint"]  # 图3-1 is no longer mentioned before it


def test_no_hint_alone_is_a_warning(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "图3-1", "下图")), check_numbering)
    assert report.codes() == [] and report.codes(WARNING) == ["numbering.no_hint"]
    assert "图3-1 出现之前" in report.of(WARNING)[0].message


def test_duplicate_gap_and_wrong_chapter(edited, apply_rule):
    dup = apply_rule(edited(lambda d: replace_text(d, "表3-2 ", "表3-1 ")), check_numbering)
    assert sorted(dup.codes()) == ["numbering.duplicate", "numbering.missing_target"]  # 表3-2 is still cited
    gap = apply_rule(edited(lambda d: replace_text(d, "图3-1 ", "图3-3 ")), check_numbering)
    assert sorted(gap.codes()) == ["numbering.gap", "numbering.missing_target"]
    chapter = apply_rule(edited(lambda d: replace_text(d, "图3-1 ", "图4-1 ")), check_numbering)
    assert sorted(chapter.codes()) == ["numbering.missing_target", "numbering.wrong_chapter"]


def test_caption_without_the_school_format(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "表3-1 ", "表1 ")), check_numbering)
    # the table that lost its number also leaves a gap before 表3-2 and makes every reference to 表3-1 dangle
    assert set(report.codes()) == {"numbering.caption_format", "numbering.gap", "numbering.missing_target"}
    assert "表题没有按「表1-1」的写法编号" in " ".join(f.message for f in report.of(ERROR))


def test_caption_separator(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "表3-1 ", "表3-1  ")), check_numbering)
    assert report.codes() == ["numbering.caption_separator"]


def test_equation_numbers(edited, apply_rule):
    half = apply_rule(edited(lambda d: replace_text(d, "（2-1）", "(2-1)")), check_numbering)
    assert half.codes() == ["numbering.equation_format"]
    missing = apply_rule(edited(lambda d: replace_text(d, "（2-3）", "")), check_numbering)
    assert sorted(missing.codes()) == ["numbering.equation_missing", "numbering.missing_target", "numbering.missing_target"]
```

Run: `uv run pytest tests/check/test_rules_numbering.py -q`
Expected: FAIL，输出含 `No module named 'thesis_format.check.rules_numbering'`

- [ ] **Step 2: 写实现**

写入 `src/thesis_format/check/rules_numbering.py`：

```python
"""Numbering check (spec 8, 3.3 rule 34): figure, table and formula numbers, references to them, hints before them."""
from __future__ import annotations

import re
import string

from thesis_format.build.docx_renumber import REF_RE, normalize_label
from thesis_format.check.context import Block, Context
from thesis_format.check.report import ERROR, WARNING

_REFERENCING = {"body", "list_item", "abstract", "abstract_en"}  # "the text": a hint has to stand here
_SCANNED = _REFERENCING | {"figure_caption", "table_caption", "table", "symbol_table"}
_LOOSE_EQUATION = re.compile(r"[（(]\s*(?P<chapter>[A-Z]|\d+)\s*[-.－–—]\s*(?P<n>\d+)\s*[)）]")


def label_regex(fmt: str) -> re.Pattern:
    """A regular expression for a numbering format such as ``图{chapter}-{n}`` (groups ``chapter``, ``n``, ``letter``)."""
    parts = []
    for literal, name, _, _ in string.Formatter().parse(fmt):
        parts.append(re.escape(literal))
        if name == "chapter":
            parts.append(r"(?P<chapter>[A-Z]|\d+)")
        elif name == "n":
            parts.append(r"(?P<n>\d+)(?!\d)")
        elif name == "letter":
            parts.append(r"(?P<letter>[A-Z])")
    return re.compile("".join(parts))


class _Numbers:
    """Defined labels and the last number of each chapter, for one pass over the document."""

    def __init__(self, ctx: Context):
        n = ctx.profile.numbering
        self.ctx, self.n = ctx, n
        self.chapter_rx, self.appendix_rx = label_regex(n.chapter), label_regex(n.appendix)
        self.defined: set[str] = set()  # "图:3-1", "表:A-1", "式:2-1"
        self.last: dict[tuple[str, str], int] = {}
        self.captions: list[tuple[str, str, Block]] = []  # (kind character, label, block)

    def scope(self, block: Block, current: str | None) -> str | None:
        text = block.text.strip()
        if block.role in ("heading_1", "conclusion"):
            match = self.chapter_rx.match(text)
            return match.group("n") if match else current
        if block.role == "appendix_heading":
            match = self.appendix_rx.match(text)
            return match.group("letter") if match else current
        return current

    def take(self, block: Block, kind: str, fmt: str, label: str, chapter: str, number: int, scope: str | None) -> None:
        """Record one numbered object and report a wrong chapter, a duplicate, a gap."""
        report = self.ctx.report
        key = f"{kind}:{normalize_label(label[len(kind):] if label.startswith(kind) else label)}"
        if scope is not None and chapter != scope:
            report.add(ERROR, "numbering.wrong_chapter", f"{label} 出现在第 {scope} 章里，编号里的章号应为 {scope}", block.where)
        previous = self.last.get((kind, chapter), 0)
        if key in self.defined:
            report.add(ERROR, "numbering.duplicate", f"{label} 重复出现", block.where)
        elif number != previous + 1:
            wanted = fmt.format(chapter=chapter, n=previous + 1)
            code = "numbering.gap" if number > previous + 1 else "numbering.order"
            report.add(ERROR, code, f"{label} 的编号不连续：前面缺 {wanted}" if number > previous + 1
                       else f"{label} 的编号比前面的小，应按出现的顺序递增", block.where)
        self.defined.add(key)
        self.last[(kind, chapter)] = max(previous, number)


def check_numbering(ctx: Context) -> None:
    if not ctx.has_roles:
        return
    state = _Numbers(ctx)
    n, report = ctx.profile.numbering, ctx.report
    captions = {"figure_caption": ("图", n.figure), "table_caption": ("表", n.table)}
    equation_rx = label_regex(n.equation)
    equations = [b for b in ctx.blocks if b.role == "equation"]
    scope = None
    label_end: dict[int, int] = {}  # block index -> where the caption's label ends
    for block in ctx.blocks:
        scope = state.scope(block, scope)
        if block.role in captions:
            kind, fmt = captions[block.role]
            _caption(ctx, state, block, kind, fmt, scope, label_end)
        elif block.role == "equation":
            _equation(ctx, state, block, equation_rx, scope, len(equations))
    _references(ctx, state, label_end)


def _caption(ctx: Context, state: _Numbers, block: Block, kind: str, fmt: str, scope, label_end: dict) -> None:
    report = ctx.report
    text = block.text.strip()
    match = label_regex(fmt).match(text)
    if not match:
        report.add(ERROR, "numbering.caption_format", f"{kind}题没有按「{fmt.format(chapter=1, n=1)}」的写法编号", block.where)
        return
    label_end[block.index] = match.end()
    state.take(block, kind, fmt, match.group(0), match.group("chapter"), int(match.group("n")), scope)
    state.captions.append((kind, match.group(0), block))
    separator = ctx.profile.numbering.caption_separator
    rest = text[match.end():]
    if rest and not (rest.startswith(separator) and not rest[len(separator):].startswith((" ", "　"))):
        report.add(ERROR, "numbering.caption_separator", f"{kind}题的编号和题目之间应是 {len(separator)} 个空格", block.where)


def _equation(ctx: Context, state: _Numbers, block: Block, rx: re.Pattern, scope, total: int) -> None:
    report, fmt = ctx.report, ctx.profile.numbering.equation
    match = rx.search(block.text)
    if match:
        state.take(block, "式", fmt, match.group(0), match.group("chapter"), int(match.group("n")), scope)
        return
    loose = _LOOSE_EQUATION.search(block.text)
    if loose:  # the number is there but written wrongly: it still exists for the references
        report.add(ERROR, "numbering.equation_format",
                   f"公式编号 {loose.group(0)} 的写法不对，应为「{fmt.format(chapter=1, n=1)}」（全角括号）", block.where)
        state.take(block, "式", fmt, loose.group(0), loose.group("chapter"), int(loose.group("n")), scope)
    elif total >= 2:
        report.add(ERROR, "numbering.equation_missing", f"公式没有编号（全文有 {total} 个公式，两个以上的公式都要编号）", block.where)


def _references(ctx: Context, state: _Numbers, label_end: dict[int, int]) -> None:
    report = ctx.report
    first: dict[str, int] = {}  # label key -> first block of the text that mentions it
    for block in ctx.blocks:
        if block.role not in _SCANNED:
            continue
        # the label at the start of a caption is the caption itself, not a reference
        text = block.text.strip()[label_end[block.index]:] if block.index in label_end else block.text
        for match in REF_RE.finditer(text):
            if match.group("kind"):
                key = f"{match.group('kind')}:{normalize_label(match.group('num'))}"
            else:
                key = "式:" + normalize_label(match.group("enum") or match.group("bare"))
            if block.role in _REFERENCING:
                first.setdefault(key, block.index)
            if key not in state.defined:
                report.add(ERROR, "numbering.missing_target", f"正文里引用了「{match.group(0)}」，文档里没有这个编号", block.where)
    for kind, label, block in state.captions:
        key = f"{kind}:{normalize_label(label[len(kind):])}"
        limit = block.index - 1 if kind == "图" else block.index  # the picture stands just above its caption
        if first.get(key, limit) >= limit:
            phrase = f"如{label}所示" if kind == "图" else f"见{label}"
            report.add(WARNING, "numbering.no_hint", f"{label} 出现之前，正文里没有提到它（例如「{phrase}」）", block.where)
```

- [ ] **Step 3: 运行测试，确认通过**

Run: `uv run pytest tests/check/test_rules_numbering.py -q`
Expected: PASS，输出含 `8 passed`

- [ ] **Step 4: 提交**

提交：

```bash
git add src/thesis_format/check tests/check
git commit -q -m "feat(check): figure, table and formula numbering, references and hints" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 8: 残留占位、声明页、本机字体、需人工核对

**Files:**
- Create: `src/thesis_format/check/rules_misc.py`
- Test: `tests/check/test_rules_misc.py`

四件事放在一个文件里，每件都很短：

- **残留占位**：用 P3 的 `placeholders.contains_placeholder` 的同一张表 `PLACEHOLDERS`，文档里还有占位文字就报错（设计第 38 条）。
- **声明页**：找到以「独创性声明」为全文的段落，其后的非空段落逐段和 `profile.declaration` 的原文比，只比声明片段的个数那么多段，比较时去掉所有空白（含全角空格和制表符），不一致的指出第一处差异。声明页后面多出来的段落不算声明的差异，另外给一条警告。
- **本机字体**：`installed_fonts()` 在 macOS 用 `system_profiler SPFontsDataType`，其他系统和 macOS 的后备用 `fc-list : family`；读不出来或没有宋体、黑体，给警告（docx 本身不受影响）。探测函数作为参数传入，测试里换成假的，不依赖本机。
- **需人工核对**：续表（12 行以上的表，这个阈值是估计值，不是规范）、物理量斜体、术语统一、目录更新后的效果（目录域还是占位文字时明说）、页眉章名一行放不放得下、两个声明是否同页（只有渲染才看得出，见 Task 15）、MathType 对象的宽度、文本框里的文字。

- [ ] **Step 1: 写失败的测试**

写入 `tests/check/test_rules_misc.py`：

```python
import subprocess
from types import SimpleNamespace

from check_helpers import append_run, replace_text
from thesis_format.check.report import ERROR, MANUAL, WARNING
from thesis_format.check.rules_format import check_format
from thesis_format.check.rules_misc import (add_manual_items, check_declaration, check_environment, check_placeholders,
                                            installed_fonts)
from thesis_format.placeholders import PLACEHOLDERS


def test_the_built_sample_has_no_placeholder_and_a_correct_declaration(docx_path, apply_rule):
    assert apply_rule(docx_path, check_placeholders, check_declaration).findings == []


def test_a_left_over_placeholder(edited, apply_rule):
    report = apply_rule(edited(lambda d: append_run(d, 83, PLACEHOLDERS["conclusion"])), check_placeholders)
    assert report.codes() == ["placeholder.left"]
    assert PLACEHOLDERS["conclusion"] in report.of(ERROR)[0].message


def test_declaration_text_must_match_the_school_text(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "特此声明。", "特此申明。")), check_declaration)
    assert report.codes() == ["declaration.mismatch"]
    assert "声明页第 4 段" in report.of(ERROR)[0].message and "特此申明" in report.of(ERROR)[0].message


def test_what_follows_the_declaration_page_is_not_compared_with_it(edited, apply_rule):
    report = apply_rule(edited(lambda d: d.add_paragraph("声明页后面多出来的一段")), check_declaration)
    assert report.codes() == [] and report.codes(WARNING) == ["declaration.extra"]
    assert "后面还有 1 段内容" in report.of(WARNING)[0].message


def test_the_red_of_a_placeholder_is_reported_once_by_the_placeholder_check(edited, apply_rule):
    path = edited(lambda d: append_run(d, 83, PLACEHOLDERS["conclusion"], color="C00000"))
    assert apply_rule(path, check_format, check_placeholders).codes() == ["placeholder.left"]


def test_a_red_latex_formula_is_listed_for_a_person_other_red_text_is_an_error(edited, apply_rule):
    latex = apply_rule(edited(lambda d: append_run(d, 83, "$x^{2}$", color="FF0000")), check_format)
    assert latex.codes() == [] and latex.codes(MANUAL) == ["manual.latex_formula"]
    other = apply_rule(edited(lambda d: append_run(d, 83, "红字", color="FF0000")), check_format)
    assert other.codes() == ["format.color"]


def test_a_missing_declaration_page(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "独创性声明", "别的标题")), check_declaration)
    assert report.codes() == ["declaration.missing"]


def test_fonts_of_this_machine(docx_path, apply_rule):
    only_song = apply_rule(docx_path, lambda ctx: check_environment(ctx, lambda: "SimSun\nArial"))
    assert only_song.codes(WARNING) == ["env.font_missing"]
    assert "没有黑体" in only_song.of(WARNING)[0].message
    both = apply_rule(docx_path, lambda ctx: check_environment(ctx, lambda: "宋体\nSimHei"))
    assert both.findings == []
    unknown = apply_rule(docx_path, lambda ctx: check_environment(ctx, lambda: None))
    assert unknown.codes(WARNING) == ["env.unknown"]


def test_installed_fonts_asks_system_profiler_first_on_a_mac():
    calls = []

    def fake(command, **kwargs):
        calls.append(command[0])
        return SimpleNamespace(returncode=0 if command[0] == "fc-list" else 1, stdout="Noto Serif CJK SC\n")

    assert installed_fonts(run=fake, platform="darwin") == "Noto Serif CJK SC\n"
    assert calls == ["system_profiler", "fc-list"]
    calls.clear()
    assert installed_fonts(run=fake, platform="linux") == "Noto Serif CJK SC\n" and calls == ["fc-list"]

    def missing(command, **kwargs):
        raise FileNotFoundError(command[0])

    assert installed_fonts(run=missing, platform="linux") is None
    assert installed_fonts(run=lambda c, **k: (_ for _ in ()).throw(subprocess.TimeoutExpired(c, 1)), platform="linux") is None


def test_manual_items_of_the_sample(docx_path, apply_rule):
    report = apply_rule(docx_path, add_manual_items)
    assert sorted(report.codes(MANUAL)) == ["manual.declaration_page", "manual.header_wrap", "manual.italic",
                                            "manual.terms", "manual.toc"]
    toc = next(f for f in report.of(MANUAL) if f.code == "manual.toc")
    assert "还没有更新" in toc.message  # the built file holds only the placeholder of the TOC field


def test_long_tables_and_mathtype_objects_are_listed(doc_with, apply_rule, tmp_path):
    rows = "".join("<w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>" for _ in range(13))
    formula = ('<w:p><w:r><w:object><o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" '
               'ProgID="Equation.DSMT4"/></w:object></w:r></w:p>')
    doc = doc_with("", f"<w:tbl><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>{rows}</w:tbl>{formula}")
    path = tmp_path / "long.docx"
    doc.save(str(path))
    report = apply_rule(path, add_manual_items)
    codes = report.codes(MANUAL)
    assert "manual.continued_table" in codes and "manual.mathtype" in codes
    assert "13 行" in next(f.message for f in report.of(MANUAL) if f.code == "manual.continued_table")
```

Run: `uv run pytest tests/check/test_rules_misc.py -q`
Expected: FAIL，输出含 `No module named 'thesis_format.check.rules_misc'`

- [ ] **Step 2: 写实现**

写入 `src/thesis_format/check/rules_misc.py`：

```python
"""Left-over placeholders, the declaration page, the fonts of this machine, and what only a person can judge."""
from __future__ import annotations

import difflib
import subprocess
import sys
from typing import Callable, Optional

from thesis_format.analyze.docx_preflight import find_textboxes
from thesis_format.analyze.docx_reader import W, is_formula_object, norm
from thesis_format.check.context import Context
from thesis_format.check.report import ERROR, MANUAL, WARNING
from thesis_format.placeholders import PLACEHOLDERS

#: a table with this many rows or more may break across pages; the number is an estimate, not a rule of the school
LONG_TABLE_ROWS = 12
_ENGLISH_NAME = {"宋体": "SimSun", "黑体": "SimHei"}


def check_placeholders(ctx: Context) -> None:
    """The red placeholders build writes for a missing part must be gone (spec 3.3 rule 38)."""
    for block in ctx.blocks:
        for text in dict.fromkeys(PLACEHOLDERS.values()):
            if text in block.text:
                ctx.report.add(ERROR, "placeholder.left", f"还留着占位文字 {text}，补写内容后重新排版", block.where)


def _first_difference(got: str, wanted: str) -> str:
    matcher = difflib.SequenceMatcher(None, got, wanted, autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag != "equal":
            return f"实际是「…{got[max(0, i1 - 4):i2 + 4]}…」，原文是「…{wanted[max(0, j1 - 4):j2 + 4]}…」"
    return ""


def check_declaration(ctx: Context) -> None:
    """The two declarations word for word (blanks ignored). That they share a page is only visible in a rendering."""
    declaration = ctx.profile.declaration
    if declaration is None:
        return
    wanted = [norm(f.text) for f in declaration.fragments]
    paragraphs = [b for b in ctx.blocks if not b.is_table]
    start = next((i for i, b in enumerate(paragraphs) if norm(b.text) == wanted[0]), None)
    if start is None:
        ctx.report.add(ERROR, "declaration.missing", f"没有找到声明页（以「{declaration.fragments[0].text}」为标题的段落）")
        return
    actual = [(b, norm(b.text)) for b in paragraphs[start:] if norm(b.text)]
    if len(actual) > len(wanted):  # the page is the last one: what comes after it is not part of it
        ctx.report.add(WARNING, "declaration.extra", f"声明页后面还有 {len(actual) - len(wanted)} 段内容，声明页应该是文档的最后一部分",
                       actual[len(wanted)][0].where)
    for k, text in enumerate(wanted, start=1):
        if k > len(actual):
            ctx.report.add(ERROR, "declaration.missing_part", f"声明页缺少第 {k} 段：「{text[:12]}…」")
            continue
        block, got = actual[k - 1]
        if got != text:
            ctx.report.add(ERROR, "declaration.mismatch",
                           f"声明页第 {k} 段和学校原文不一致：{_first_difference(got, text)}", block.where)


def installed_fonts(run: Callable = subprocess.run, platform: str = sys.platform) -> Optional[str]:
    """Text that lists the installed fonts, or None when this machine cannot be asked."""
    commands = [["fc-list", ":", "family"]]
    if platform == "darwin":
        commands.insert(0, ["system_profiler", "SPFontsDataType"])
    for command in commands:
        try:
            done = run(command, capture_output=True, text=True, timeout=120)
        except (OSError, subprocess.SubprocessError):
            continue
        if done.returncode == 0 and done.stdout.strip():
            return done.stdout
    return None


def check_environment(ctx: Context, probe: Callable[[], Optional[str]]) -> None:
    listing = probe()
    if listing is None:
        ctx.report.add(WARNING, "env.unknown", "读不出本机装了哪些字体，没有核对宋体、黑体")
        return
    lowered = listing.lower()
    fonts = ctx.profile.fonts
    for name in dict.fromkeys((fonts.cjk_body, fonts.cjk_heading)):
        names = [name.lower(), _ENGLISH_NAME.get(name, name).lower()]
        if not any(n in lowered for n in names):
            ctx.report.add(WARNING, "env.font_missing", f"本机没有{name}：在本机导出的 PDF 会用替代字体，docx 本身不受影响")


def add_manual_items(ctx: Context) -> None:
    """What the program cannot judge reliably; listed so that a person looks (spec 3.2 last row, 8)."""
    report, blocks = ctx.report, ctx.blocks
    for block in blocks:
        rows = len(block.element.findall(W + "tr")) if block.is_table and block.role == "table" else 0
        if rows >= LONG_TABLE_ROWS:
            report.add(MANUAL, "manual.continued_table",
                       f"表格有 {rows} 行，更新域后看一下有没有跨页，跨页的表要手动加「（续表）」", block.where)
    objects = sum(1 for b in blocks for r in b.element.iter(W + "r") if r.find(W + "object") is not None and is_formula_object(r))
    if objects:
        report.add(MANUAL, "manual.mathtype", f"有 {objects} 处公式是 MathType 等公式对象，程序量不出宽度，宽公式的编号位置要在 WPS 里看一下")
    for index in find_textboxes(ctx.doc):
        report.add(MANUAL, "manual.textbox", "这里有文本框或形状，里面的文字不会套用格式，要手动检查", blocks[index - 1].where)
    placeholder = ctx.profile.toc.placeholder
    if any(placeholder in b.text for b in blocks):
        report.add(MANUAL, "manual.toc", "目录域还没有更新（还是占位文字）：在 WPS 或 Word 里全选后按 F9，目录和图表清单选「更新整个目录」")
    else:
        report.add(MANUAL, "manual.toc", "更新目录后，核对页码、层级、缩进和字体")
    report.add(MANUAL, "manual.italic", "物理量符号是否用斜体、单位是否用正体（程序不判断）")
    report.add(MANUAL, "manual.terms", "全文的术语、简称是否统一")
    report.add(MANUAL, "manual.header_wrap", "页眉右侧的章名在一行里放不放得下，要看渲染后的页面")
    report.add(MANUAL, "manual.declaration_page", "两个声明是否在同一页（只有渲染后才看得出）")
```

- [ ] **Step 3: 运行测试，确认通过**

Run: `uv run pytest tests/check/test_rules_misc.py -q`
Expected: PASS，输出含 `11 passed`

- [ ] **Step 4: 提交**

提交：

```bash
git add src/thesis_format/check tests/check
git commit -q -m "feat(check): placeholders, declaration text, local fonts and manual items" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 9: `run_check` 和命令行 `thesis-format check`

**Files:**
- Create: `src/thesis_format/check/runner.py`
- Modify: `src/thesis_format/cli.py`
- Modify: `tests/conftest.py`（追加一个自动使用的 fixture，测试不去问本机装了哪些字体）
- Test: `tests/check/test_cli_check.py`

`run_check` 把前面的规则串起来。命令：`thesis-format check <任意.docx> --school bigc [--structure structure.json] [-o 报告.md]`。有错误时退出码是 1，否则 0；不给 `-o` 就把 Markdown 打到标准输出。`-o` 指向被检查的文件本身时拒绝（复用 `refuse_overwrite`）。

- [ ] **Step 1: 写失败的测试**

追加到 `tests/conftest.py` 末尾：

```python


@pytest.fixture(autouse=True)
def no_real_font_probe(monkeypatch):
    """``check`` asks the machine which fonts it has (system_profiler takes seconds); tests never do that."""
    monkeypatch.setattr("thesis_format.check.runner.installed_fonts", lambda: "SimSun SimHei")
```

写入 `tests/check/test_cli_check.py`：

```python
import pytest

from check_helpers import set_rpr
from thesis_format.cli import main


def test_check_writes_a_report_and_exits_with_the_error_state(edited, tmp_path, capsys):
    bad = edited(lambda d: set_rpr(d, 23, '<w:sz w:val="21"/>'))
    report = tmp_path / "r.md"
    assert main(["check", str(bad), "--school", "bigc", "-o", str(report)]) == 1
    assert "错误 1 条" in capsys.readouterr().out
    text = report.read_text(encoding="utf-8")
    assert "正文字号是五号（10.5 磅），应为小四（12 磅）" in text and "## 需人工核对" in text


def test_check_prints_the_report_without_o_and_exits_0_without_errors(docx_path, capsys):
    assert main(["check", str(docx_path), "--school", "bigc"]) == 0
    out = capsys.readouterr().out
    assert out.startswith("# 格式检查报告") and "## 错误（0）" in out


def test_check_refuses_to_overwrite_the_checked_file(docx_path, tmp_path, capsys):
    import shutil

    copy = tmp_path / "c.docx"
    shutil.copy(docx_path, copy)
    assert main(["check", str(copy), "--school", "bigc", "-o", str(copy)]) == 1
    assert "覆盖原文件" in capsys.readouterr().err


def test_check_reports_a_file_that_is_no_docx(tmp_path, capsys):
    fake = tmp_path / "x.docx"
    fake.write_text("not a docx", encoding="utf-8")
    assert main(["check", str(fake), "--school", "bigc"]) == 1
    assert "错误：" in capsys.readouterr().err


def test_check_needs_a_school(docx_path):
    with pytest.raises(SystemExit) as exit_:
        main(["check", str(docx_path)])
    assert exit_.value.code == 2
```

Run: `uv run pytest tests/check/test_cli_check.py -q`
Expected: FAIL，报 `No module named 'thesis_format.check.runner'`（上面追加的自动 fixture 先找不到这个模块）

- [ ] **Step 2: 写 `run_check`**

写入 `src/thesis_format/check/runner.py`：

```python
"""Run every rule of the check command on one file."""
from __future__ import annotations

from pathlib import Path
from typing import Callable, Optional

from thesis_format.check.context import build_context
from thesis_format.check.report import Report
from thesis_format.check.rules_citations import check_citations
from thesis_format.check.rules_format import check_format
from thesis_format.check.rules_misc import (add_manual_items, check_declaration, check_environment, check_placeholders,
                                            installed_fonts)
from thesis_format.check.rules_numbering import check_numbering
from thesis_format.check.rules_page import check_page
from thesis_format.check.rules_tables import check_tables
from thesis_format.profile import Profile

RULES = (check_format, check_tables, check_page, check_citations, check_numbering, check_placeholders, check_declaration)


def run_check(path: Path, profile: Profile, structure_path: Optional[Path] = None,
              fonts_probe: Optional[Callable[[], Optional[str]]] = None) -> Report:
    """Check any .docx against ``profile``; ``structure_path`` is a confirmed structure.json of this very file."""
    report = Report(source=path.name, school=profile.school)
    ctx = build_context(path, profile, structure_path, report)
    for rule in RULES:
        rule(ctx)
    check_environment(ctx, fonts_probe or installed_fonts)
    add_manual_items(ctx)
    return report
```

- [ ] **Step 3: 接进命令行**

在 `src/thesis_format/cli.py` 中，把：

```python
from thesis_format.build.from_markdown import build_from_markdown
from thesis_format.errors import BuildError, MarkdownError
```

替换为：

```python
from thesis_format.build.from_markdown import build_from_markdown
from thesis_format.check.runner import run_check
from thesis_format.errors import BuildError, MarkdownError, refuse_overwrite
```

在 `src/thesis_format/cli.py` 中，把：

```python
    return parser


def _analyze(args) -> int:
```

替换为：

```python
    check = sub.add_parser("check", help="检查任意 .docx 的格式、引用、编号，输出 Markdown 报告（有错误时退出码为 1）")
    check.add_argument("docx", help="要检查的 .docx，不限于本工具生成的")
    check.add_argument("--school", required=True, help="学校名（如 bigc）或 profile.yaml 的路径")
    check.add_argument("--structure", help="这个文件自己的 structure.json（sha256 要对得上），给了就用它里面确认过的角色")
    check.add_argument("-o", "--output", help="报告（.md）的输出路径，不给就打印到屏幕")
    return parser


def _check(args) -> int:
    profile = load_profile(args.school)
    docx = Path(args.docx)
    report = run_check(docx, profile, Path(args.structure) if args.structure else None)
    text = report.markdown()
    if args.output:
        output = Path(args.output)
        refuse_overwrite(output, docx)
        output.parent.mkdir(parents=True, exist_ok=True)
        output.write_text(text, encoding="utf-8")
        print(f"已写入 {output}：{report.summary()}")
    else:
        print(text)
    return 1 if report.errors else 0


def _analyze(args) -> int:
```

在 `src/thesis_format/cli.py` 中，把：

```python
        return {"analyze": _analyze, "build": _build}[args.command](args)
```

替换为：

```python
        return {"analyze": _analyze, "build": _build, "check": _check}[args.command](args)
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/check -q`
Expected: PASS，输出含 `passed`

- [ ] **Step 5: 提交**

提交：

```bash
git add src/thesis_format tests
git commit -q -m "feat(check): run_check and the check command" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 10: 端到端验收（build 的结果零错误，问题样本只报指定的那几条）

**Files:**
- Test: `tests/check/test_e2e_markdown.py`
- Test: `tests/word_draft/test_check_e2e.py`

这一步不写新代码，只验证设计 §10 的验收标准：

1. Markdown 示例论文和 Word 合规样本经过 build 之后，`check` **零错误**（警告和需人工核对可以有）。
2. 问题样本（在 build 的结果上只改一处）必须报出预先指定的那几条：级别、code、位置（第几块或第几节）、完整消息逐条相等，条数相等，没有别的错误或警告，需人工核对的条数也不变。规则以后如果重复报同一处，这些测试会失败。
3. 默认模式补了红字占位的文件，`check` 报 `placeholder.left`；`--partial` 的文件不报。
4. 没经过 build 的原始初稿也能检查：不崩溃，报出格式错误；给了对得上的 `structure.json` 就用它的角色。

若这里有测试失败，先判断是检查规则的误报还是 build 真的有问题：误报改规则，build 的问题记下来报告，不要为了让测试通过去放宽规则。

- [ ] **Step 1: 写 Markdown 路径的测试**

写入 `tests/check/test_e2e_markdown.py`：

```python
import re

import pytest

from check_helpers import append_run, replace_text, set_ppr, set_rpr
from docx.oxml.ns import qn
from docx.shared import Mm
from thesis_format.check.report import ERROR, MANUAL, WARNING
from thesis_format.check.runner import run_check


def test_the_built_sample_has_zero_errors(docx_path, built_sample):
    report = run_check(docx_path, built_sample[1])
    assert report.errors == 0, report.markdown()
    assert report.roles_from == "自动识别（analyze）"
    assert report.undetermined == {}


def vertical_line(doc):
    from check_helpers import block

    cell = block(doc, 52).find(qn("w:tr")).find(qn("w:tc"))
    left = cell.find(qn("w:tcPr")).find(qn("w:tcBorders")).find(qn("w:left"))
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "4")


#: name -> (the change, every error and warning that must come out: (level, code, where, message), nothing else)
PROBLEMS = {
    "body size": (lambda d: set_rpr(d, 23, '<w:sz w:val="21"/>'),
                  [("error", "format.size", "第 23 块", "正文字号是五号（10.5 磅），应为小四（12 磅）")]),
    "line spacing": (lambda d: set_ppr(d, 23, '<w:spacing w:line="360" w:lineRule="auto"/>'),
                     [("error", "format.line", "第 23 块", "正文行距是1.5 倍行距，应为固定值 20 磅")]),
    "uncited reference": (lambda d: replace_text(d, "[12]", "[11]"),
                          [("error", "citation.uncited", "第 75 块", "参考文献 [12] 没有在正文里被引用")]),
    "number beyond the list": (lambda d: append_run(d, 83, "[13]", superscript=True),
                               [("error", "citation.out_of_range", "第 83 块", "引用编号 [13] 超出文献条数（共 12 条）")]),
    "citation in a heading": (lambda d: append_run(d, 22, "[1]", superscript=True),
                              [("error", "citation.in_heading", "第 22 块", "标题里不能有引用：[1]")]),
    "dangling figure reference": (lambda d: replace_text(d, "图3-1", "图3-2"),
                                  [("error", "numbering.missing_target", "第 58 块", "正文里引用了「图3-2」，文档里没有这个编号"),
                                   ("warning", "numbering.no_hint", "第 60 块", "图3-1 出现之前，正文里没有提到它（例如「如图3-1所示」）")]),
    "left-over placeholder": (lambda d: append_run(d, 83, "【此处缺少结论，请补写】"),
                              [("error", "placeholder.left", "第 83 块", "还留着占位文字 【此处缺少结论，请补写】，补写内容后重新排版")]),
    "declaration text": (lambda d: replace_text(d, "特此声明。", "特此申明。"),
                         [("error", "declaration.mismatch", "第 87 块", "声明页第 4 段和学校原文不一致：实际是「…特此申明。…」，原文是「…特此声明。…」")]),
    "left margin of one section": (lambda d: setattr(d.sections[2], "left_margin", Mm(20)),
                                   [("error", "page.margin", "第 3 节", "左边距是 20.0 mm，应为 25.0 mm")]),
    "vertical table line": (vertical_line,
                            [("error", "table.vertical", "第 52 块", "三线表不应有竖线（左右边线和列间竖线都不要）")]),
}


def signature(report) -> list[tuple[str, str, str, str]]:
    """Every error and warning as (level, code, where, message); ``where`` is cut after "第 N 块" or "第 N 节"."""
    return [(f.severity, f.code, re.match(r"第 \d+ [块节]", f.where).group(0), f.message)
            for f in report.findings if f.severity in (ERROR, WARNING)]


@pytest.mark.parametrize("name", PROBLEMS)
def test_each_problem_is_reported_exactly_and_nothing_else(name, edited, built_sample):
    change, expected = PROBLEMS[name]
    report = run_check(edited(change), built_sample[1])
    assert signature(report) == expected, report.markdown()
    assert len(report.of(MANUAL)) == 5  # the five standing items, nothing added
```

Run: `uv run pytest tests/check/test_e2e_markdown.py -q`
Expected: PASS，输出含 `11 passed`

- [ ] **Step 2: 写 Word 路径的测试**

P3 的合规样本是为了测试 build 写的，它的**内容**有三处和参考文献对不上：正文、图题、表格单元格、脚注一共引用了 [1]～[6]，列表只有 3 条；脚注里的 [6] 比图题里的 [4]、[5] 先出现；附录里有一句以「表A-1」开头的话，但附录里没有这张表。这是样本的问题，不是检查的误报。所以本任务在样本的副本上把这几处改对（补三条参考文献，引用按出现顺序改成 [4]、[5]、[6]，去掉不存在的「表A-1」），再 build、再 check。

写入 `tests/word_draft/clean_draft.py`：

```python
"""The P3 compliant draft with its citations, references and one sentence put right (see test_check_e2e.py)."""
from pathlib import Path

from docx_samples import edit_part


def _document(xml: str) -> str:
    xml = (xml.replace("整体技术路线[4]", "整体技术路线[5]").replace("1200[5]", "1200[6]")
           .replace("表A-1 给出了各层的参数设置。", "附录给出了各层的参数设置。"))
    last = "300-315.</w:t></w:r></w:p>"
    assert xml.count(last) == 1
    more = "".join(f"<w:p><w:r><w:t>[{n}] 作者{n}. 题目{n}[J]. 期刊, 2023, {n}(1): 1-9.</w:t></w:r></w:p>" for n in (4, 5, 6))
    return xml.replace(last, last + more)


def fix_content(source: Path, work: Path) -> Path:
    """Write ``work/clean.docx``: ``source`` with three more references and the citations in order."""
    step = edit_part(source, work / "step.docx", "word/document.xml", _document)
    return edit_part(step, work / "clean.docx", "word/footnotes.xml", lambda x: x.replace("补充说明[6]", "补充说明[4]"))
```

追加到 `tests/word_draft/conftest.py` 末尾：

```python


@pytest.fixture()
def clean(tmp_path, make_draft):
    """``clean(problem=None)``: the compliant draft (or a problem variant) with its content put right; returns the path."""
    from clean_draft import fix_content

    def make(problem: str | None = None) -> Path:
        return fix_content(make_draft(problem), tmp_path)

    return make
```

写入 `tests/word_draft/test_check_e2e.py`：

```python
from thesis_format.check.runner import run_check
from thesis_format.profile import load_profile

PROFILE = load_profile("bigc")


def test_the_built_compliant_draft_has_zero_errors(clean, run_source):
    run = run_source(clean(), ["figures", "tables"])
    report = run_check(run.output, PROFILE)
    assert report.errors == 0, report.markdown()
    assert set(report.undetermined) <= {"缩进"}  # the kept numbered list takes its indent from the numbering level


def test_a_draft_with_a_missing_part_gets_placeholders_and_check_reports_them(clean, run_source):
    report = run_check(run_source(clean("no_abstract")).output, PROFILE)
    # no_abstract drops the Chinese and the English abstract: each comes back as a red text and a red keywords line
    assert report.codes() == ["placeholder.left"] * 4, report.markdown()


def test_partial_mode_leaves_nothing_to_report(clean, run_source):
    run = run_source(clean("no_abstract"), partial=True)
    assert run_check(run.output, PROFILE).errors == 0


def test_the_raw_draft_is_checked_without_a_crash(built_draft):
    report = run_check(built_draft.source, PROFILE)
    codes = set(report.codes())
    assert report.errors > 0
    assert "format.size" in codes or "format.line" in codes
    assert report.markdown().startswith("# 格式检查报告")


def test_the_raw_draft_uses_its_own_confirmed_structure(built_draft):
    report = run_check(built_draft.source, PROFILE, built_draft.structure)
    assert built_draft.structure.name in report.roles_from and "已人工确认" in report.roles_from


def test_a_reference_list_with_a_gap_is_found_in_the_raw_draft(make_draft):
    assert "reference.numbering" in run_check(make_draft("reference_gap"), PROFILE).codes()
```

Run: `uv run pytest tests/word_draft/test_check_e2e.py -q`
Expected: PASS，输出含 `6 passed`

- [ ] **Step 3: 提交**

提交：

```bash
git add tests
git commit -q -m "test(check): built documents have zero errors, planted problems are reported exactly" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 11: `thesis-format format`（analyze → build → check 一步走完）

**Files:**
- Modify: `src/thesis_format/cli.py`
- Test: `tests/test_cli_format.py`
- Test: `tests/word_draft/test_format_command.py`

`format <输入> --school bigc [-o 输出.docx] [--lists …] [--partial]` 依次执行三步，中间文件放在输出文件旁边：`<输出>.structure.json`、`<输出>.check.md`。输出文件默认是输入文件旁边的 `<输入名>_排版.docx`。

- 旁边已经有 `.structure.json` 并且它的 sha256 和源文件对得上，就沿用它（用户确认过的角色不会被重新 analyze 覆盖）；对不上就重新 analyze。
- 还有低置信度、没人确认的块时，停在 analyze 之后，退出码 3，列出这些块，提示怎么改、怎么继续。不会替用户决定这些块的角色。
- build 失败（退出码 1）就不跑 check。check 有错误时退出码 1，否则 0。

- [ ] **Step 1: 写失败的测试**

写入 `tests/test_cli_format.py`：

```python
import shutil

from thesis_format.cli import main


def test_format_runs_analyze_build_and_check_on_markdown(tmp_path, root, make_figures, capsys):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    assert main(["format", str(tmp_path / "thesis.md"), "--school", "bigc"]) == 0
    for name in ("thesis_排版.docx", "thesis_排版.structure.json", "thesis_排版.check.md"):
        assert (tmp_path / name).is_file(), name
    out = capsys.readouterr().out
    assert "错误 0 条" in out
    assert "## 错误（0）" in (tmp_path / "thesis_排版.check.md").read_text(encoding="utf-8")


def test_format_needs_a_school(tmp_path):
    import pytest

    with pytest.raises(SystemExit) as exit_:
        main(["format", str(tmp_path / "x.md")])
    assert exit_.value.code == 2
```

写入 `tests/word_draft/test_format_command.py`：

```python
import json

from thesis_format.cli import main


def test_format_stops_for_the_low_confidence_blocks_and_goes_on_after_they_are_confirmed(clean, tmp_path, capsys):
    source = clean()
    assert main(["format", str(source), "--school", "bigc"]) == 3
    out = capsys.readouterr().out
    assert "实验设置" in out and "还有 1 个块没有确认" in out
    assert not (tmp_path / "clean_排版.docx").exists()  # nothing was built

    structure = tmp_path / "clean_排版.structure.json"
    data = json.loads(structure.read_text(encoding="utf-8"))
    for block in data["blocks"]:  # what the user does: decide the role of each listed block
        if block["confidence"] < 0.8:
            block.update(role="heading_3", confirmed=True)
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")

    assert main(["format", str(source), "--school", "bigc"]) == 0
    out = capsys.readouterr().out
    assert "源文件没有变" in out and "错误 0 条" in out
    assert (tmp_path / "clean_排版.docx").is_file() and (tmp_path / "clean_排版.check.md").is_file()


def test_format_analyzes_again_when_the_source_changed(clean, tmp_path, capsys):
    source = clean()
    assert main(["format", str(source), "--school", "bigc"]) == 3
    capsys.readouterr()
    structure = tmp_path / "clean_排版.structure.json"
    data = json.loads(structure.read_text(encoding="utf-8"))
    data["sha256"] = "0" * 64  # as if the draft had been edited after the analysis
    structure.write_text(json.dumps(data), encoding="utf-8")
    assert main(["format", str(source), "--school", "bigc"]) == 3
    assert "源文件没有变" not in capsys.readouterr().out
```

Run: `uv run pytest tests/test_cli_format.py tests/word_draft/test_format_command.py -q`
Expected: FAIL，输出含 `invalid choice: 'format'`

- [ ] **Step 2: 写实现**

在 `src/thesis_format/cli.py` 中，把：

```python
from thesis_format.structure import StructureError, load_structure
```

替换为：

```python
from thesis_format.structure import StructureError, load_structure, resolve_source
```

在 `src/thesis_format/cli.py` 中，把：

```python
    return parser


def _check(args) -> int:
```

替换为：

```python
    fmt = sub.add_parser("format", help="依次执行 analyze、build、check；还有没确认的低置信度块时停在 analyze 之后（退出码 3）")
    fmt.add_argument("input", help="Markdown（.md）或 Word 初稿（.docx）")
    fmt.add_argument("--school", required=True, help="学校名（如 bigc）或 profile.yaml 的路径")
    fmt.add_argument("-o", "--output", help="输出的 .docx，默认是输入文件旁边的 <输入名>_排版.docx")
    fmt.add_argument("--lists", help="清单选项，逗号分隔：figures,tables,symbols")
    fmt.add_argument("--partial", action="store_true", help="只对 Word 初稿有效：缺少的部分只给警告，不补占位页")
    return parser


def _reusable(structure_path: Path, source: Path) -> bool:
    """A structure.json next to the output that still belongs to ``source`` (same file, same bytes)."""
    if not structure_path.is_file():
        return False
    try:
        return resolve_source(load_structure(structure_path), structure_path) == source.resolve()
    except StructureError:
        return False


def _format(args) -> int:
    source = Path(args.input)
    output = Path(args.output) if args.output else source.with_name(f"{source.stem}_排版.docx")
    structure_path = output.with_suffix(".structure.json")
    reused = _reusable(structure_path, source)
    if reused:
        print(f"沿用 {structure_path}（源文件没有变，里面确认过的角色都保留）")
    else:
        code = _analyze(argparse.Namespace(input=args.input, output=str(structure_path)))
        if code:
            return code
    structure = load_structure(structure_path)
    review = structure.needs_review()
    if review:
        if reused:
            for block in review:
                print(f"  第 {block.index} 个块 {block.role}（{block.confidence}）：{block.text}")
        print(f"停在 analyze 之后：还有 {len(review)} 个块没有确认。请改 {structure_path} 里这些块的 role，"
              "并把 confirmed 设为 true，然后重新运行同一条 format 命令（会沿用这份 structure.json）。")
        return 3
    code = _build(argparse.Namespace(structure=str(structure_path), school=args.school, output=str(output),
                                     lists=args.lists, partial=args.partial))
    if code:
        return code
    return _check(argparse.Namespace(docx=str(output), school=args.school, structure=None,
                                     output=str(output.with_suffix(".check.md"))))


def _check(args) -> int:
```

在 `src/thesis_format/cli.py` 中，把：

```python
        return {"analyze": _analyze, "build": _build, "check": _check}[args.command](args)
```

替换为：

```python
        return {"analyze": _analyze, "build": _build, "check": _check, "format": _format}[args.command](args)
```

- [ ] **Step 3: 运行测试，确认通过**

Run: `uv run pytest tests/test_cli_format.py tests/word_draft/test_format_command.py -q`
Expected: PASS，输出含 `4 passed`

- [ ] **Step 4: 提交**

提交：

```bash
git add src/thesis_format/cli.py tests
git commit -q -m "feat(cli): the format command runs analyze, build and check, and stops at unconfirmed blocks" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 12: 仓库边界、LICENSE、打包元数据

**Files:**
- Create: `LICENSE`、`README.md`（这里只是占位，Task 16 整个重写）
- Modify: `pyproject.toml`、`.gitignore`
- Test: `tests/test_repo_boundary.py`
- Test: `tests/test_packaging.py`

**仓库边界（设计 §11）**：`北京印刷学院研究生学位论文撰写规范/`、`trial/`、仓库根目录下的 docx 已经在 `.gitignore` 里。这一步补上根目录的 `.doc`、`.pdf`，并写一个测试：已提交的文件里不能出现这些目录，也不能出现任何 `.docx`、`.doc`、`.pdf`（测试用的 docx 都由代码生成，不提交二进制）；几个典型路径必须被 `git check-ignore` 认出来。测试在 CI 里每次都跑，所以有人误提交就会失败。**声明页原文能不能公开不在这里决定**，见 Task 17 的人工检查点。

**打包**：现在 `pip install` 装出来的包里没有 `schools/`（它在仓库根目录，不在 `src/thesis_format` 里），`--school bigc` 会找不到配置。`profile.schools_dir()` 已经会找包里的 `thesis_format/schools`，所以只要在 wheel 里用 `force-include` 把 `schools/` 放进去。测试真的构建 wheel、装进临时虚拟环境、跑一次 `check`。

- [ ] **Step 1: 写失败的测试**

写入 `tests/test_repo_boundary.py`：

```python
import shutil
import subprocess
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
pytestmark = pytest.mark.skipif(shutil.which("git") is None or not (ROOT / ".git").exists(), reason="needs a git checkout")

REFERENCE_DIR = "北京印刷学院研究生学位论文撰写规范/"


def git(*args: str) -> subprocess.CompletedProcess:
    return subprocess.run(["git", *args], cwd=ROOT, capture_output=True, text=True)


def test_no_reference_material_and_no_office_file_is_tracked():
    tracked = [p for p in git("ls-files", "-z").stdout.split("\0") if p]
    forbidden = [p for p in tracked
                 if p.startswith((REFERENCE_DIR, "trial/")) or p.lower().endswith((".docx", ".doc", ".pdf"))]
    assert forbidden == []


@pytest.mark.parametrize("path", [
    REFERENCE_DIR + "研究生学位论文撰写规范.pdf",
    REFERENCE_DIR,
    "trial/draft.docx",
    "我的初稿.docx",
    "我的初稿.doc",
    "我的初稿.pdf",
    "examples/bigc-sample/out/thesis.docx",
])
def test_gitignore_excludes_the_private_material(path):
    assert git("check-ignore", "-q", path).returncode == 0, path
```

写入 `tests/test_packaging.py`：

```python
import shutil
import subprocess
import sys
import zipfile

import pytest

pytestmark = pytest.mark.skipif(shutil.which("uv") is None, reason="uv builds the wheel")
_NETWORK = ("failed to fetch", "dns error", "error sending request", "connection", "timed out", "network", "offline")


def run_uv(*args, **kwargs):
    """Run uv. Building and installing download packages: without a network the test is skipped with that reason
    (and uv's last line), any other failure fails the test with uv's whole message."""
    done = subprocess.run(["uv", *args], capture_output=True, text=True, **kwargs)
    if done.returncode != 0:
        if any(word in done.stderr.lower() for word in _NETWORK):
            pytest.skip(f"uv could not reach the package index (no network?): {done.stderr.strip().splitlines()[-1]}")
        pytest.fail(f"uv {' '.join(args)} failed:\n{done.stderr}")
    return done


@pytest.fixture(scope="module")
def wheel(tmp_path_factory, root):
    out = tmp_path_factory.mktemp("wheel")
    run_uv("build", "--wheel", "--out-dir", str(out), cwd=root)
    return next(out.glob("*.whl"))


def test_the_wheel_carries_the_school_files_and_the_metadata(wheel):
    with zipfile.ZipFile(wheel) as z:
        names = z.namelist()
        meta = z.read(next(n for n in names if n.endswith(".dist-info/METADATA"))).decode("utf-8")
    assert "thesis_format/schools/bigc/profile.yaml" in names
    assert "thesis_format/schools/bigc/declaration.yaml" in names
    assert "thesis_format/check/runner.py" in names
    assert not any(n.startswith(("trial", "北京印刷学院")) or n.endswith((".docx", ".pdf")) for n in names)
    assert "License-Expression: MIT" in meta
    assert "Flechazo-ran" in meta
    assert "Requires-Python: >=3.10" in meta


def test_an_installed_wheel_checks_a_document(wheel, tmp_path, built_sample):
    docx_path = built_sample[0] / "thesis.docx"
    venv = tmp_path / "venv"
    run_uv("venv", "--python", sys.executable, str(venv))
    bin_dir = venv / ("Scripts" if sys.platform == "win32" else "bin")
    run_uv("pip", "install", "--python", str(bin_dir / "python"), str(wheel))
    done = subprocess.run([str(bin_dir / "thesis-format"), "check", str(docx_path), "--school", "bigc"],
                          capture_output=True, text=True)
    assert done.returncode == 0, done.stdout + done.stderr
    assert "## 错误（0）" in done.stdout
```

Run: `uv run pytest tests/test_repo_boundary.py tests/test_packaging.py -q`
Expected: FAIL，输出含 `thesis_format/schools/bigc/profile.yaml`

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_repo_boundary.py tests/test_packaging.py -q`
Expected: FAIL，输出含 `thesis_format/schools/bigc/profile.yaml`

- [ ] **Step 3: 补 .gitignore、LICENSE、README 占位、pyproject**

在 `.gitignore` 中，把：

```
# user drafts and trial outputs (never commit)
/*.docx
/trial/
```

替换为：

```
# user drafts and trial outputs (never commit)
/*.docx
/*.doc
/*.pdf
/trial/
```

署名用 `git config user.name`，执行时先运行 `git config user.name` 确认，下面是写计划时的结果。

写入 `LICENSE`：

```
MIT License

Copyright (c) 2026 Flechazo-ran

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

`pyproject.toml` 的 `readme` 要指向一个存在的文件，所以先放一个占位，Task 16 会整个重写它。

写入 `README.md`：

```
# thesis-format
```

在 `pyproject.toml` 中，把：

```toml
description = "Format Chinese degree theses in Word (docx) from Markdown or messy drafts"
requires-python = ">=3.10"
license = { text = "MIT" }
```

替换为：

```toml
description = "Format a degree thesis into a school-compliant Word (docx) file from Markdown or a messy Word draft, and check the result"
readme = "README.md"
requires-python = ">=3.10"
license = "MIT"
license-files = ["LICENSE"]
authors = [{ name = "Flechazo-ran" }]
keywords = ["thesis", "docx", "word", "formatting", "chinese", "markdown"]
classifiers = [
    "Development Status :: 4 - Beta",
    "Environment :: Console",
    "Intended Audience :: Education",
    "Natural Language :: Chinese (Simplified)",
    "Operating System :: OS Independent",
    "Programming Language :: Python :: 3",
    "Programming Language :: Python :: 3.10",
    "Programming Language :: Python :: 3.11",
    "Programming Language :: Python :: 3.12",
    "Programming Language :: Python :: 3.13",
    "Topic :: Office/Business",
    "Topic :: Text Processing :: Markup",
]
```

在 `pyproject.toml` 中，把：

```toml
[project.scripts]
thesis-format = "thesis_format.cli:main"
```

替换为：

```toml
[project.scripts]
thesis-format = "thesis_format.cli:main"

# The GitHub address is a placeholder until the repository exists (Task 17 asks the user for the real one).
[project.urls]
Homepage = "https://github.com/Flechazo-ran/thesis-format"
Repository = "https://github.com/Flechazo-ran/thesis-format"
Issues = "https://github.com/Flechazo-ran/thesis-format/issues"
```

在 `pyproject.toml` 中，把：

```toml
[tool.hatch.build.targets.wheel]
packages = ["src/thesis_format"]
```

替换为：

```toml
[tool.hatch.build.targets.wheel]
packages = ["src/thesis_format"]

# the school profiles live next to src/ in a checkout; profile.schools_dir() looks for them here in an installed package
[tool.hatch.build.targets.wheel.force-include]
"schools" = "thesis_format/schools"
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_repo_boundary.py tests/test_packaging.py -q`
Expected: PASS，输出含 `10 passed`

- [ ] **Step 5: 提交**

提交：

```bash
git add .gitignore LICENSE README.md pyproject.toml tests
git commit -q -m "chore: license, package metadata, the school profiles in the wheel, repository boundary test" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 13: SKILL.md（给 agent 的工作流程）

**Files:**
- Create: `skill/SKILL.md`
- Create: `skill/agents/openai.yaml`
- Test: `tests/test_skill.py`

设计 §9：SKILL.md 只写**流程和硬约束**，不写任何格式参数（字号、行距、边距、字体名），参数都在 `schools/*/profile.yaml` 里，这样不同的 agent 得到同样的结果。

约定（2026-12-06 查证，来源见下）：

- Claude Code：`~/.claude/skills/<name>/SKILL.md`，必需的是 `description`（建议写），`name` 默认取目录名。来源：code.claude.com/docs/en/skills。
- Codex：同样读 `SKILL.md`（Agent Skills 开放规范），用户级目录 `~/.agents/skills/`，仓库级 `.agents/skills/`，`name` 和 `description` 必填，`name` 只能小写字母、数字和连字符并和目录名一致，`description` 不超过 1024 字符；可选的 `agents/openai.yaml` 里有 `interface`、`policy.allow_implicit_invocation`。AGENTS.md 没有「引用 skill」的专用语法，只是纯文字指令。来源：developers.openai.com/codex/skills、agentskills.io/specification。**这些是读文档得到的，没有在 Codex 里实测**，所以 SKILL.md 和 README 里写的是最保守的做法（符号链接到 `~/.agents/skills/`，再在 AGENTS.md 里用一句话指路），并注明首次使用时核实。
- 所以 `name` 取 `thesis-format`，小写加连字符，两边都合法；仓库里放在 `skill/`，安装时目录名要叫 `thesis-format`。

- [ ] **Step 1: 写失败的测试**

写入 `tests/test_skill.py`：

```python
import re
from pathlib import Path

import yaml

from thesis_format.cli import build_parser

SKILL = Path(__file__).resolve().parents[1] / "skill"


def read_skill() -> tuple[dict, str]:
    text = (SKILL / "SKILL.md").read_text(encoding="utf-8")
    _, front, body = text.split("---\n", 2)
    return yaml.safe_load(front), body


def test_frontmatter_is_valid_for_claude_code_and_codex():
    meta, _ = read_skill()
    assert set(meta) == {"name", "description"}
    assert re.fullmatch(r"[a-z0-9]+(-[a-z0-9]+)*", meta["name"]) and len(meta["name"]) <= 64
    assert meta["name"] == "thesis-format"
    assert 0 < len(meta["description"]) <= 1024
    for trigger in ("论文", "docx", "排版", "检查", "北京印刷学院"):
        assert trigger in meta["description"], trigger


def test_the_skill_names_no_format_parameter():
    _, body = read_skill()
    assert not re.search(r"\d\s*(pt|磅|mm|cm|字符|倍行距)", body)
    for word in ("小四", "五号", "三号", "小三", "宋体", "黑体", "Times New Roman", "行距", "页边距"):
        assert word not in body, word


def test_the_hard_constraints_are_written_down():
    _, body = read_skill()
    for rule in ("不改原文件", "不手改 XML", "格式只以模板为准", "不替用户决定低置信度块的角色"):
        assert rule in body, rule


def test_every_command_the_skill_runs_exists():
    _, body = read_skill()
    commands = set(re.findall(r"thesis-format ([a-z]+)", body))
    available = set(build_parser()._subparsers._group_actions[0].choices)
    assert {"analyze", "build", "check", "format"} <= commands
    assert commands <= available, commands - available
    for flag in ("--partial", "--structure", "--school"):
        assert flag in body, flag


def test_the_workflow_steps_and_where_to_install_are_there():
    _, body = read_skill()
    for needle in ("修订", "批注", "低置信度", "--partial", "更新域", "续表", "红字", "需人工核对",
                   "~/.claude/skills/thesis-format", "~/.agents/skills", "AGENTS.md", "未实测"):
        assert needle in body, needle


def test_codex_metadata_file():
    data = yaml.safe_load((SKILL / "agents" / "openai.yaml").read_text(encoding="utf-8"))
    assert set(data) == {"interface", "policy"}
    assert data["policy"] == {"allow_implicit_invocation": True}
    assert data["interface"]["display_name"] and data["interface"]["short_description"]
```

Run: `uv run pytest tests/test_skill.py -q`
Expected: FAIL，输出含 `FileNotFoundError`

- [ ] **Step 2: 写 SKILL.md 和 openai.yaml**

写入 `skill/SKILL.md`：

````markdown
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
````

写入 `skill/agents/openai.yaml`：

```yaml
# Optional metadata for Codex. Read from the Codex documentation (2026-12-06), not yet run in Codex.
interface:
  display_name: "论文排版 thesis-format"
  short_description: "把论文排成学校要求的 Word 格式，并检查格式和引用编号"
policy:
  allow_implicit_invocation: true
```

- [ ] **Step 3: 运行测试，确认通过**

Run: `uv run pytest tests/test_skill.py -q`
Expected: PASS，输出含 `6 passed`

- [ ] **Step 4: 提交**

提交：

```bash
git add skill tests/test_skill.py
git commit -q -m "docs(skill): workflow and hard constraints for agents (Claude Code and Codex)" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 14: GitHub Actions（测试矩阵、schema 测试、渲染测试的工作流）

**Files:**
- Create: `scripts/fetch_xsd.py`
- Create: `ci/fonts.conf`
- Create: `.github/workflows/ci.yml`
- Modify: `pyproject.toml`（pytest 标记 `render`，开发依赖加 `pymupdf`）
- Test: `tests/test_ci_workflow.py`
- Test: `tests/test_fetch_xsd.py`

这个任务只写**工作流和它用到的文件**，渲染测试本身在 Task 15。

**ECMA-376 Transitional XSD 的来源（已核实）**：

- URL：`https://ecma-international.org/wp-content/uploads/ECMA-376-4_5th_edition_december_2016.zip`，是 Ecma 官方 ECMA-376 第五版 Part 4 的下载页（`https://ecma-international.org/publications-and-standards/standards/ecma-376/`）上列出的文件，8,471,820 字节，SHA-256 `bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd`（2026-12-06 下载核对）。里面的 `OfficeOpenXML-XMLSchema-Transitional.zip` 就是 Transitional 的 XSD（`wml.xsd`、`shared-math.xsd` 等 26 个文件）。
- **许可**：zip 和 XSD 文件里都没有单独的许可文件或许可声明（对所有 XSD 搜索 `copyright`、`licen` 没有匹配）。Ecma 的版权政策管着这份材料，条款我没有逐条核实，所以**不把 XSD 放进仓库**，只在 CI 里按上面的 URL 下载，用 SHA-256 校验，放在 runner 的临时目录。
- `wml.xsd` 导入了 `http://www.w3.org/XML/1998/namespace` 但没有写 `schemaLocation`，lxml 找不到 `xml:space`。`fetch_xsd.py` 在解压后写一个只声明 `xml:lang`、`xml:space`、`xml:base`、`xml:id` 的小 `xml.xsd`，并给这个导入补上 `schemaLocation="xml.xsd"`（P1、P2 做过同样的处理，结果一致）。
- 下载失败重试三次，最后失败就让 schema 这个 job 失败，不静默跳过。

**LibreOffice 和字体（读文档的结论，没有在本机跑过，本机没有 LibreOffice）**：

- Ubuntu 24.04 的 apt 包：`libreoffice-writer`（24.2.x）、`python3-uno`、`fonts-noto-cjk`（含 `Noto Serif CJK SC`、`Noto Sans CJK SC`）、`fonts-liberation`（`Liberation Serif`，和 Times New Roman 度量兼容）。思源宋体、思源黑体就是 Noto CJK 的同一套字体，没有单独的 apt 包。
- `ci/fonts.conf` 用 `<alias binding="same"><family>宋体</family><prefer>…` 的写法，把宋体、SimSun 映射到 Noto Serif CJK SC，黑体、SimHei 映射到 Noto Sans CJK SC，Times New Roman 映射到 Liberation Serif。**公式字体 Cambria Math 映射到 Latin Modern Math**（不能映射到 Liberation Serif：公式用的数学符号、上下限、根号需要有数学表的字体）。Ubuntu 24.04 的 `fonts-lmodern` 包带 `latinmodern-math.otf`，并带一份把它所在目录加进 fontconfig 的配置（用 packages.ubuntu.com 上的文件列表核实，没有在 24.04 上装过）；渲染测试断言 PDF 里嵌入的字体名含 Latin Modern。这份文件的语法用本机 fontconfig 2.17 加解压后的 Noto 字体验证过：`fc-match 宋体` 得到 Noto Serif CJK SC，`fc-match 黑体` 得到 Noto Sans CJK SC，`fc-match "Times New Roman"` 得到 Liberation Serif。LibreOffice 在 Linux 上的字体回退会调用 fontconfig（读源码得知），但它自己的字体替换表和 fontconfig 谁先生效没有从源码确认，所以渲染测试里要断言 PDF 里嵌入的字体名，不能只信映射。
- **`w:updateFields` 对 LibreOffice 没有效果**（源码里没有处理它），所以不能指望转换时更新目录；要用 Python-UNO 脚本在导出前调用 `getDocumentIndexes()[i].update()`，见 Task 15。UNO 脚本必须用系统的 `/usr/bin/python3`（`python3-uno` 装在系统 Python 里，uv 的解释器看不到 `uno`）。
- 工作流用 `ubuntu-24.04`，不用 `ubuntu-latest`（现在指向 26.04，LibreOffice 版本和字体包都会变）。
- Action 都锁定到提交的 SHA，版本号写在同一行的注释里（2026-12-07 用 `git ls-remote` 从各仓库的 tag 查到的）：`actions/checkout` v7.0.1 是 `3d3c42e5…`，`actions/upload-artifact` v7.0.2 是 `cf430e03…`，`astral-sh/setup-uv` v10.4.2 是 `36300bab…`（和它 README 里写的 SHA 一致）。升级时重新查 SHA，不要只改注释。依赖用 `uv sync --locked`：`uv.lock` 和 `pyproject.toml` 对不上时 CI 直接失败，不会悄悄换版本。
- **带 `continue-on-error: true` 的 `render` job 不能当发布门禁**：它红了整个工作流也是绿的。去掉这一行之前必须先完成 Task 17 的首次 CI 核实（`render-smoke` 绿、`render` 的每条断言对着上传的 PDF 核对过）。工作流里这一行上方的注释写明了这一点。
- **这个工作流用 actionlint 做了语法检查；它不能证明 action 的行为，也不能证明 LibreOffice 那部分能跑通。凡是写着「CI 首次运行时核实」的地方，第一次推送后要看实际结果。**

- [ ] **Step 1: 写失败的测试**

写入 `tests/test_ci_workflow.py`：

```python
import re
from pathlib import Path

import yaml

try:
    import tomllib
except ModuleNotFoundError:  # Python 3.10
    import tomli as tomllib

ROOT = Path(__file__).resolve().parents[1]
WORKFLOW = yaml.safe_load((ROOT / ".github/workflows/ci.yml").read_text(encoding="utf-8"))
PYPROJECT = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))


def steps(job: str) -> list[dict]:
    return WORKFLOW["jobs"][job]["steps"]


def test_the_matrix_covers_every_supported_python():
    matrix = WORKFLOW["jobs"]["test"]["strategy"]["matrix"]["python-version"]
    classifiers = [c.rsplit(" ", 1)[1] for c in PYPROJECT["project"]["classifiers"]
                   if re.fullmatch(r"Programming Language :: Python :: 3\.\d+", c)]
    assert matrix == classifiers == ["3.10", "3.11", "3.12", "3.13"]
    assert PYPROJECT["project"]["requires-python"] == ">=3.10"


def test_jobs_and_their_gates():
    assert set(WORKFLOW["jobs"]) == {"test", "schema", "render-smoke", "render"}
    assert WORKFLOW["jobs"]["render"]["needs"] == "render-smoke"
    # the assertion stage may fail without blocking until the first run on GitHub showed what LibreOffice does
    assert WORKFLOW["jobs"]["render"]["continue-on-error"] is True
    assert "continue-on-error" not in WORKFLOW["jobs"]["render-smoke"]


def test_every_action_is_pinned_to_a_commit_and_the_dependencies_are_locked():
    text = (ROOT / ".github/workflows/ci.yml").read_text(encoding="utf-8")
    uses = re.findall(r"^\s*(?:- )?uses: (\S+)(.*)$", text, flags=re.M)
    assert len(uses) >= 8
    for action, comment in uses:
        assert re.fullmatch(r"[\w.-]+/[\w.-]+@[0-9a-f]{40}", action), action
        assert re.fullmatch(r" # v\d+\.\d+\.\d+", comment), (action, comment)  # the version the SHA stands for
    syncs = [s["run"] for job in WORKFLOW["jobs"].values() for s in job["steps"] if s.get("run", "").startswith("uv sync")]
    assert syncs and all(run == "uv sync --locked" for run in syncs)
    for name in ("render-smoke", "render"):
        assert WORKFLOW["jobs"][name]["runs-on"] == "ubuntu-24.04"


def test_the_render_job_says_it_is_not_a_release_gate():
    text = (ROOT / ".github/workflows/ci.yml").read_text(encoding="utf-8")
    assert "NOT a release gate" in text.split("continue-on-error: true")[0]


def test_the_render_marker_is_off_by_default_and_the_render_jobs_switch_it_on():
    options = PYPROJECT["tool"]["pytest"]["ini_options"]
    assert any(m.startswith("render:") for m in options["markers"])
    assert "not render" in options["addopts"]
    smoke = " ".join(s.get("run", "") for s in steps("render-smoke"))
    full = " ".join(s.get("run", "") for s in steps("render"))
    assert "-m render" in smoke and "-k smoke" in smoke
    assert "-m render" in full and "-k smoke" not in full


def test_the_schema_job_downloads_and_verifies_the_schemas():
    text = " ".join(s.get("run", "") for s in steps("schema")) + str(steps("schema"))
    assert "scripts/fetch_xsd.py" in text and "OOXML_XSD_DIR" in text
    assert "fonts-lmodern" in " ".join(s.get("run", "") for s in steps("render"))  # the math font


def test_the_fetch_script_pins_the_download():
    source = (ROOT / "scripts/fetch_xsd.py").read_text(encoding="utf-8")
    assert "ECMA-376-4_5th_edition_december_2016.zip" in source
    assert "bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd" in source


def test_the_font_mapping_names_the_two_school_fonts():
    text = (ROOT / "ci/fonts.conf").read_text(encoding="utf-8")
    for family in ("宋体", "SimSun", "黑体", "SimHei", "Times New Roman", "Cambria Math", "Noto Serif CJK SC",
                   "Noto Sans CJK SC", "Liberation Serif", "Latin Modern Math"):
        assert f"<family>{family}</family>" in text, family
    cambria = text.split("<family>Cambria Math</family>")[1].split("</alias>")[0]
    assert "Latin Modern Math" in cambria and "Liberation" not in cambria  # a text font is no math font
```

Run: `uv run pytest tests/test_ci_workflow.py -q`
Expected: FAIL，输出含 `FileNotFoundError`

- [ ] **Step 2: 写 `scripts/fetch_xsd.py`**

写入 `scripts/fetch_xsd.py`：

```python
"""Download the ECMA-376 Transitional XML schemas into a folder, for tests/test_schema_validation.py.

    python3 scripts/fetch_xsd.py DIR

The schemas are not part of the repository (see the plan of P4 for the source and the licence note). The download
is checked against a pinned SHA-256, so a changed or broken file stops the run instead of changing test results.
Then set ``OOXML_XSD_DIR=DIR`` and run pytest.
"""
from __future__ import annotations

import hashlib
import io
import sys
import time
import urllib.request
import zipfile
from pathlib import Path

URL = "https://ecma-international.org/wp-content/uploads/ECMA-376-4_5th_edition_december_2016.zip"
SHA256 = "bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd"
INNER = "OfficeOpenXML-XMLSchema-Transitional.zip"
IMPORT = '<xsd:import namespace="http://www.w3.org/XML/1998/namespace"/>'
#: wml.xsd and the schemas it imports; a download that lacks one of them is refused
REQUIRED = ("wml.xsd", "shared-math.xsd", "shared-commonSimpleTypes.xsd", "shared-relationshipReference.xsd",
            "shared-customXmlSchemaProperties.xsd", "dml-wordprocessingDrawing.xsd", "dml-main.xsd")
#: wml.xsd imports the xml: namespace without a schemaLocation; this stands in for https://www.w3.org/2001/xml.xsd
XML_XSD = """<?xml version="1.0"?>
<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" targetNamespace="http://www.w3.org/XML/1998/namespace" xml:lang="en">
  <xs:attribute name="lang" type="xs:language"/>
  <xs:attribute name="space"><xs:simpleType><xs:restriction base="xs:NCName"><xs:enumeration value="default"/><xs:enumeration value="preserve"/></xs:restriction></xs:simpleType></xs:attribute>
  <xs:attribute name="base" type="xs:anyURI"/>
  <xs:attribute name="id" type="xs:ID"/>
</xs:schema>
"""


def download(url: str, tries: int = 3) -> bytes:
    for attempt in range(1, tries + 1):
        try:
            with urllib.request.urlopen(url, timeout=120) as response:
                return response.read()
        except OSError as exc:
            print(f"download failed ({attempt}/{tries}): {exc}", file=sys.stderr)
            if attempt == tries:
                raise
            time.sleep(5 * attempt)
    raise AssertionError("unreachable")


def main(argv: list[str]) -> int:
    if len(argv) != 2:
        print(__doc__, file=sys.stderr)
        return 2
    target = Path(argv[1])
    data = download(URL)
    digest = hashlib.sha256(data).hexdigest()
    if digest != SHA256:
        print(f"SHA-256 of the download is {digest}, expected {SHA256}", file=sys.stderr)
        return 1
    with zipfile.ZipFile(io.BytesIO(data)) as outer:
        member = next((n for n in outer.namelist() if Path(n).name == INNER), None)  # wherever the archive keeps it
        if member is None:
            print(f"{INNER} is not in the download", file=sys.stderr)
            return 1
        inner = zipfile.ZipFile(io.BytesIO(outer.read(member)))
    target.mkdir(parents=True, exist_ok=True)
    for info in inner.infolist():
        name = Path(info.filename).name  # flat, and never a path that leaves the folder
        if name.endswith(".xsd"):
            (target / name).write_bytes(inner.read(info))
    missing = [name for name in REQUIRED if not (target / name).is_file()]
    if missing:
        print(f"the schemas {missing} are not in the download", file=sys.stderr)
        return 1
    (target / "xml.xsd").write_text(XML_XSD, encoding="utf-8")
    wml = target / "wml.xsd"
    text = wml.read_text(encoding="utf-8")
    if IMPORT not in text:
        print("wml.xsd no longer has the expected xml: namespace import", file=sys.stderr)
        return 1
    wml.write_text(text.replace(IMPORT, IMPORT[:-2] + ' schemaLocation="xml.xsd"/>'), encoding="utf-8")
    print(f"schemas written to {target}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
```

Run: `python3 scripts/fetch_xsd.py <临时目录>/ooxml-xsd-p4`
Expected: PASS，输出含 `schemas written to <临时目录>/ooxml-xsd-p4`

Run: `OOXML_XSD_DIR=<临时目录>/ooxml-xsd-p4 uv run pytest tests/test_schema_validation.py -q`
Expected: PASS，输出含 `passed`

下面的测试不联网：用自己造的 zip 代替下载。

写入 `tests/test_fetch_xsd.py`：

```python
import importlib.util
import io
import zipfile
from pathlib import Path

import pytest

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "fetch_xsd.py"
WML = '<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema">\n  <xsd:import namespace="http://www.w3.org/XML/1998/namespace"/>\n</xsd:schema>'


def load():
    spec = importlib.util.spec_from_file_location("fetch_xsd", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def archive(module, names, nested="sub/folder/") -> bytes:
    inner = io.BytesIO()
    with zipfile.ZipFile(inner, "w") as z:
        for name in names:
            z.writestr(f"schemas/{name}", WML if name == "wml.xsd" else "<xsd:schema xmlns:xsd='http://www.w3.org/2001/XMLSchema'/>")
    outer = io.BytesIO()
    with zipfile.ZipFile(outer, "w") as z:
        z.writestr(f"{nested}{module.INNER}", inner.getvalue())
    return outer.getvalue()


def run(monkeypatch, module, data, target):
    import hashlib

    monkeypatch.setattr(module, "download", lambda url, tries=3: data)
    monkeypatch.setattr(module, "SHA256", hashlib.sha256(data).hexdigest())
    return module.main(["fetch_xsd.py", str(target)])


def test_the_members_are_found_by_name_and_the_xml_import_is_patched(monkeypatch, tmp_path):
    module = load()
    assert run(monkeypatch, module, archive(module, module.REQUIRED), tmp_path / "xsd") == 0
    assert sorted(p.name for p in (tmp_path / "xsd").iterdir()) == sorted([*module.REQUIRED, "xml.xsd"])
    assert 'schemaLocation="xml.xsd"' in (tmp_path / "xsd" / "wml.xsd").read_text(encoding="utf-8")


def test_a_download_without_a_required_schema_is_refused(monkeypatch, tmp_path, capsys):
    module = load()
    assert run(monkeypatch, module, archive(module, module.REQUIRED[:-1]), tmp_path / "xsd") == 1
    assert "dml-main.xsd" in capsys.readouterr().err


def test_a_changed_download_is_refused(monkeypatch, tmp_path, capsys):
    module = load()
    monkeypatch.setattr(module, "download", lambda url, tries=3: b"not the pinned file")
    assert module.main(["fetch_xsd.py", str(tmp_path / "xsd")]) == 1
    assert "SHA-256" in capsys.readouterr().err
```

Run: `uv run pytest tests/test_fetch_xsd.py -q`
Expected: PASS，输出含 `3 passed`

- [ ] **Step 3: 写 `ci/fonts.conf` 和工作流**

写入 `ci/fonts.conf`：

```xml
<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "urn:fontconfig:fonts.dtd">
<!-- Maps the two school fonts and Times New Roman to open-source fonts, so a LibreOffice rendering on CI is repeatable. -->
<fontconfig>
  <alias binding="same"><family>宋体</family><prefer><family>Noto Serif CJK SC</family></prefer></alias>
  <alias binding="same"><family>SimSun</family><prefer><family>Noto Serif CJK SC</family></prefer></alias>
  <alias binding="same"><family>NSimSun</family><prefer><family>Noto Serif CJK SC</family></prefer></alias>
  <alias binding="same"><family>黑体</family><prefer><family>Noto Sans CJK SC</family></prefer></alias>
  <alias binding="same"><family>SimHei</family><prefer><family>Noto Sans CJK SC</family></prefer></alias>
  <alias binding="same"><family>Times New Roman</family><prefer><family>Liberation Serif</family></prefer></alias>
  <alias binding="same"><family>Cambria Math</family><prefer><family>Latin Modern Math</family></prefer></alias>
</fontconfig>
```

写入 `.github/workflows/ci.yml`：

```yaml
name: ci

on:
  push:
    branches: [main]
  pull_request:

permissions:
  contents: read

jobs:
  test:
    runs-on: ubuntu-24.04
    strategy:
      fail-fast: false
      matrix:
        python-version: ["3.10", "3.11", "3.12", "3.13"]
    steps:
      - uses: actions/checkout@3d3c42e5aac5ba805825da76410c181273ba90b1 # v7.0.1
      - uses: astral-sh/setup-uv@36300bab3f61b84e19f32b6bd26b7897f3c7e951 # v10.4.2
        with:
          python-version: ${{ matrix.python-version }}
          enable-cache: true
      - run: uv sync --locked
      - run: uv run pytest -q

  schema:
    runs-on: ubuntu-24.04
    steps:
      - uses: actions/checkout@3d3c42e5aac5ba805825da76410c181273ba90b1 # v7.0.1
      - uses: astral-sh/setup-uv@36300bab3f61b84e19f32b6bd26b7897f3c7e951 # v10.4.2
        with:
          python-version: "3.12"
          enable-cache: true
      - run: uv sync --locked
      - name: Download the ECMA-376 Transitional schemas
        run: python3 scripts/fetch_xsd.py "$RUNNER_TEMP/ooxml-xsd"
      - name: Validate the generated parts against the schemas
        env:
          OOXML_XSD_DIR: ${{ runner.temp }}/ooxml-xsd
        run: uv run pytest -q

  render-smoke:
    runs-on: ubuntu-24.04
    steps:
      - uses: actions/checkout@3d3c42e5aac5ba805825da76410c181273ba90b1 # v7.0.1
      - uses: astral-sh/setup-uv@36300bab3f61b84e19f32b6bd26b7897f3c7e951 # v10.4.2
        with:
          python-version: "3.12"
          enable-cache: true
      - name: Install LibreOffice and the open-source CJK fonts
        run: |
          sudo apt-get update
          sudo apt-get install -y --no-install-recommends libreoffice-writer python3-uno fonts-noto-cjk fonts-liberation fonts-lmodern
          mkdir -p ~/.config/fontconfig
          cp ci/fonts.conf ~/.config/fontconfig/fonts.conf
          fc-cache -f
          fc-match 宋体
          fc-match 黑体
          fc-match "Cambria Math"
          soffice --version
      - run: uv sync --locked
      - name: Smoke test, the documents convert and have text
        run: uv run pytest -q -m render -k smoke
      - uses: actions/upload-artifact@cf430e030ddbb5b0abf93d22962f4752f3646cd9 # v7.0.2
        if: always()
        with:
          name: render-smoke-pdf
          path: build/render/*.pdf
          if-no-files-found: ignore

  render:
    needs: render-smoke
    # NOT a release gate while this line is here: a red "render" job does not fail the workflow. The assertions were written
    # without having seen LibreOffice's output. Remove these two lines only after the first run on GitHub was checked
    # against the uploaded PDFs (see Task 17).
    continue-on-error: true
    runs-on: ubuntu-24.04
    steps:
      - uses: actions/checkout@3d3c42e5aac5ba805825da76410c181273ba90b1 # v7.0.1
      - uses: astral-sh/setup-uv@36300bab3f61b84e19f32b6bd26b7897f3c7e951 # v10.4.2
        with:
          python-version: "3.12"
          enable-cache: true
      - name: Install LibreOffice and the open-source CJK fonts
        run: |
          sudo apt-get update
          sudo apt-get install -y --no-install-recommends libreoffice-writer python3-uno fonts-noto-cjk fonts-liberation fonts-lmodern
          mkdir -p ~/.config/fontconfig
          cp ci/fonts.conf ~/.config/fontconfig/fonts.conf
          fc-cache -f
      - run: uv sync --locked
      - name: Render tests, page numbers, headers, chapter titles, contents, table rules, declarations
        run: uv run pytest -q -m render
      - uses: actions/upload-artifact@cf430e030ddbb5b0abf93d22962f4752f3646cd9 # v7.0.2
        if: always()
        with:
          name: render-pdf
          path: build/render/*.pdf
          if-no-files-found: ignore
```

在 `pyproject.toml` 中，把：

```toml
[dependency-groups]
dev = ["pytest"]
```

替换为：

```toml
[dependency-groups]
dev = ["pytest", "pymupdf", "tomli>=2; python_version < '3.11'"]
```

在 `pyproject.toml` 中，把：

```toml
[tool.pytest.ini_options]
testpaths = ["tests"]
```

替换为：

```toml
[tool.pytest.ini_options]
testpaths = ["tests"]
markers = ["render: converts documents with LibreOffice and reads the PDF; needs LibreOffice and CJK fonts, so it runs on CI only (pytest -m render)"]
addopts = "-m 'not render'"
```

在 `.gitignore` 中，把：

```
.pytest_cache/
```

替换为（必须写 `/build/`，带前导斜杠只匹配仓库根目录。写成 `build/` 会连 `src/thesis_format/build/` 一起忽略，hatchling 打包时遵守 `.gitignore`，wheel 里就没有这个包，`tests/test_packaging.py` 会报 `No module named 'thesis_format.build'`）：

```
.pytest_cache/
/build/
```

- [ ] **Step 4: 运行测试，确认通过，并用 actionlint 检查工作流**

Run: `uv lock`
Expected: PASS，开发依赖加了 pymupdf 和 tomli，锁文件要跟着更新

Run: `uv lock --check`
Expected: PASS，退出码 0（锁文件和 pyproject 一致，uv sync --locked 才不会在 CI 里失败）

Run: `uv run pytest tests/test_ci_workflow.py -q`
Expected: PASS，输出含 `8 passed`

Run: `actionlint .github/workflows/ci.yml`
Expected: PASS，没有输出，退出码 0。没有 actionlint 时先安装（macOS 用 brew，其他系统从 https://github.com/rhysd/actionlint/releases 下载）；计划作者用 1.7.12 跑过

- [ ] **Step 5: 提交**

提交：

```bash
git add scripts ci .github pyproject.toml uv.lock .gitignore tests/test_ci_workflow.py tests/test_fetch_xsd.py
git commit -q -m "ci: test matrix, schema validation with a pinned download, LibreOffice render jobs" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 15: 渲染测试（LibreOffice 转 PDF，PyMuPDF 断言）

**Files:**
- Create: `tests/render/pdf_helpers.py`
- Create: `ci/docx_to_pdf_uno.py`
- Create: `tests/render/lo_convert.py`
- Create: `tests/render/conftest.py`
- Create: `tests/render/test_render_smoke.py`
- Create: `tests/render/test_render_layout.py`
- Test: `tests/render/test_pdf_helpers.py`

**哪些能在本机验证，哪些不能（先读这一段）：**

| 部分 | 本机能不能跑 | 怎么降低风险 |
|---|---|---|
| `pdf_helpers.py`（读页脚页码、页眉、章标题位置、线宽） | **能**，用 PyMuPDF 自己造的 PDF | `test_pdf_helpers.py` 不带 `render` 标记，和普通测试一起跑，CI 的每个 Python 版本都跑 |
| `ci/docx_to_pdf_uno.py`（Python-UNO 更新目录再导出 PDF） | **不能**，本机没有 LibreOffice，也没有 `uno` 模块。只能做语法检查 | API 名都在 LibreOffice 的 API 文档里核实过（见 Task 14 的调研）；先在 CI 上只跑冒烟测试，通过了再看断言 |
| `test_render_smoke.py` | **不能**（没有 `soffice` 时整体 skip） | 只断言「能转出 PDF、有文字、页数够、UNO 脚本能更新目录」。**推送后第一次 CI 里 `render-smoke` 必须是绿的，这是硬门槛**（Task 17 的检查点把它写成了必须项） |
| `test_render_layout.py`（页码、页眉、章标题位置、目录、三线表线宽、声明同页、嵌入字体、公式用数学字体） | **不能** | 工作流里它是独立的 job，`continue-on-error: true`，**在这一行去掉之前它不是发布门禁**。第一次运行后必须对着 artifact 里的 PDF 把每条断言核对完，才能去掉这一行 |

LibreOffice 的渲染只是回归基线，**不能代替 Word 和 WPS 的人工验收**：LibreOffice 的排版和 Word、WPS 不完全一样，字体也换成了开源字体。这一点要写进 README 和最后的汇报里（Task 16、17）。

**写断言时不知道的事（都标在测试的注释里，「CI 首次运行时核实」）**：

1. LibreOffice 导出的 PDF 不写 `/PageLabels`（读源码得到的结论），所以页码从页脚文字读，不用 `page.get_label()`。
2. 表格边框在 PDF 里是描边线还是填充的细矩形，查不到。`horizontal_rules` 两种都认。
3. 目录更新两遍的页数会不会稳定、`TOC \t "图题,1"` 这类按样式收集的域能不能被 LibreOffice 更新，没有实测。

- [ ] **Step 1: 写读 PDF 的辅助函数的失败测试**

写入 `tests/render/test_pdf_helpers.py`：

```python
import pymupdf
import pytest

from pdf_helpers import footer_number, header_right, horizontal_rules, pages_with, roman_to_int, title_tops


def new_pdf() -> pymupdf.Document:
    return pymupdf.open()


def text(page, xy, string, size=10.5):
    page.insert_text(xy, string, fontname="china-s", fontsize=size)


def test_roman_numbers():
    assert [roman_to_int(s) for s in ("I", "IV", "IX", "XIV", "XL")] == [1, 4, 9, 14, 40]
    assert roman_to_int("") is None and roman_to_int("ABC") is None
    for wrong in ("IIII", "IC", "VX", "IIV", "XXXX", "VV"):  # only the strict forms are page numbers
        assert roman_to_int(wrong) is None, wrong


def test_footer_number_reads_roman_arabic_and_nothing():
    doc = new_pdf()
    for label in ("III", "12", None):
        page = doc.new_page(width=595, height=842)
        text(page, (70, 300), "正文里的 5 和 IV 不算页码")
        if label:
            page.insert_text((290, 800), label, fontsize=9)
    assert [footer_number(p) for p in doc] == [("roman", 3), ("arabic", 12), None]


def test_header_right_is_what_follows_the_fixed_left_text():
    doc = new_pdf()
    page = doc.new_page(width=595, height=842)
    text(page, (70, 55), "北京印刷学院硕士学位论文")
    text(page, (420, 55), "实验与分析")
    text(page, (70, 200), "正文")
    assert header_right(page, "北京印刷学院硕士学位论文") == "实验与分析"
    assert header_right(page, "别的学校") is None


def test_title_tops_only_counts_large_chapter_lines():
    doc = new_pdf()
    for top in (120, 121):
        page = doc.new_page(width=595, height=842)
        text(page, (70, top), "第1章  引言", size=16)
        text(page, (70, 300), "第1章  引言 ........ 3", size=12)  # a contents entry is small
    tops = title_tops(doc)
    assert [n for n, _ in tops] == [0, 1]
    assert tops[1][1] - tops[0][1] == pytest.approx(1.0, abs=0.01)


def test_horizontal_rules_see_strokes_and_thin_filled_rectangles():
    doc = new_pdf()
    page = doc.new_page(width=595, height=842)
    shape = page.new_shape()
    shape.draw_line((100, 300), (400, 300))
    shape.finish(width=1.5, color=(0, 0, 0))
    shape.draw_line((100, 320), (400, 320))
    shape.finish(width=0.75, color=(0, 0, 0))
    shape.draw_rect(pymupdf.Rect(100, 340, 400, 341.5))
    shape.finish(width=0, fill=(0, 0, 0), color=None)
    shape.draw_line((100, 360), (130, 360))  # too short to be a table rule
    shape.finish(width=1.0, color=(0, 0, 0))
    shape.commit()
    rules = horizontal_rules(page)
    assert [round(t, 2) for _, t in rules] == [1.5, 0.75, 1.5]
    assert [y for y, _ in rules] == pytest.approx([300, 320, 340.75], abs=0.1)


def test_pages_with():
    doc = new_pdf()
    for words in ("目录", "第1章  引言", "第1章  引言 结论"):
        text(doc.new_page(width=595, height=842), (70, 100), words)
    assert pages_with(doc, "引言") == [1, 2] and pages_with(doc, "没有") == []
```

Run: `uv run pytest tests/render/test_pdf_helpers.py -q`
Expected: FAIL，输出含 `No module named 'pdf_helpers'`

- [ ] **Step 2: 写辅助函数**

写入 `tests/render/pdf_helpers.py`：

```python
"""Reading a rendered PDF: footer page numbers, header text, chapter title positions, table rules."""
from __future__ import annotations

import re
from typing import Optional

import pymupdf

MM = 72 / 25.4  # points per millimetre
_ROMAN = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}


_STRICT_ROMAN = re.compile(r"M{0,3}(CM|CD|D?C{0,3})(XC|XL|L?X{0,3})(IX|IV|V?I{0,3})")


def roman_to_int(text: str) -> Optional[int]:
    """The value of an upper-case Roman numeral in its one standard form; None for "", "IIII", "IC" and the like."""
    if not text or not _STRICT_ROMAN.fullmatch(text):
        return None
    total = 0
    for c, following in zip(text, text[1:] + " "):
        value = _ROMAN[c]
        total += -value if _ROMAN.get(following, 0) > value else value
    return total


def _band(page, top_mm: float, bottom_mm: float) -> str:
    """The text between two distances from the top edge of the page, blanks removed."""
    clip = pymupdf.Rect(0, top_mm * MM, page.rect.width, bottom_mm * MM)
    return "".join(page.get_text("text", clip=clip).split())


def footer_number(page, band_mm: float = 22.0) -> Optional[tuple[str, int]]:
    """``("roman", 3)`` or ``("arabic", 12)`` from the foot of the page; None when it holds no page number.

    The foot is 15 mm from the edge and the text area ends 25 mm from it, so the lowest 22 mm hold only the number.
    """
    height_mm = page.rect.height / MM
    text = _band(page, height_mm - band_mm, height_mm)
    if text.isdigit():
        return "arabic", int(text)
    value = roman_to_int(text)
    return ("roman", value) if value else None


def header_right(page, left: str, band_mm: float = 26.0) -> Optional[str]:
    """The text after the fixed left part of the header (the top 26 mm of the page); None when the page has no such header."""
    text = _band(page, 0, band_mm)
    prefix = "".join(left.split())
    return text[len(prefix):] if text.startswith(prefix) else None


def title_tops(doc, pattern: str = r"第\d+章", min_size: float = 15.0) -> list[tuple[int, float]]:
    """``(page index, top of the line)`` of every large line that starts like a chapter title.

    A contents entry is set in a small size and is not counted.
    """
    found = []
    for number, page in enumerate(doc):
        for block in page.get_text("dict")["blocks"]:
            for line in block.get("lines", []):
                text = "".join(s["text"] for s in line["spans"]).replace(" ", "").replace("　", "")
                if re.match(pattern, text) and max(s["size"] for s in line["spans"]) >= min_size:
                    found.append((number, line["bbox"][1]))
    return found


def horizontal_rules(page, min_length: float = 50.0) -> list[tuple[float, float]]:
    """``(y, thickness)`` of the long horizontal lines of a page, top to bottom.

    A rule can be a stroked line (its width is the thickness) or a thin filled rectangle (its height is); both count.
    """
    rules: dict[float, float] = {}
    for path in page.get_drawings():
        for item in path["items"]:
            if item[0] == "l":
                a, b = item[1], item[2]
                if abs(a.y - b.y) < 0.01 and abs(a.x - b.x) >= min_length:
                    rules[round(a.y, 1)] = path.get("width") or 0.0
            elif item[0] == "re":
                rect = item[1]
                if rect.height < 3 and rect.width >= min_length:
                    rules[round(rect.y0 + rect.height / 2, 1)] = rect.height
    return sorted(rules.items())


def pages_with(doc, needle: str) -> list[int]:
    return [n for n, page in enumerate(doc) if needle in "".join(page.get_text("text").split())]
```

- [ ] **Step 3: 运行测试，确认通过**

Run: `uv run pytest tests/render/test_pdf_helpers.py -q`
Expected: PASS，输出含 `6 passed`

- [ ] **Step 4: 提交**

提交：

```bash
git add tests/render/pdf_helpers.py tests/render/test_pdf_helpers.py
git commit -q -m "test(render): helpers that read page numbers, headers, titles and rules from a PDF" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

- [ ] **Step 5: 写 Python-UNO 转换脚本（本机只能做语法检查）**

LibreOffice 导入 docx 时不会重算目录（读源码：没有任何地方处理 `w:updateFields`），所以导出 PDF 前要用 UNO 调 `XDocumentIndex.update()`。这个脚本必须由系统的 `/usr/bin/python3` 运行（`python3-uno` 装在系统 Python 里）。

写入 `ci/docx_to_pdf_uno.py`：

```python
#!/usr/bin/python3
"""docx -> PDF with headless LibreOffice, updating every index (the contents, the lists) first.

Run it with the SYSTEM python: ``import uno`` comes from the apt package python3-uno, not from pip or uv.

    /usr/bin/python3 ci/docx_to_pdf_uno.py in.docx out.pdf [--passes 2]

Not run on the author's machine (no LibreOffice there). The API names were checked against
https://api.libreoffice.org/docs/idl/ref/ ; the first run on CI is the real test.
"""
import argparse
import os
import pathlib
import subprocess
import sys
import tempfile
import time

import uno
from com.sun.star.beans import PropertyValue


def pv(name, value):
    prop = PropertyValue()
    prop.Name = name
    prop.Value = value
    return prop


def connect(pipe, proc, timeout=60.0):
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    url = f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext"
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if proc.poll() is not None:
            raise RuntimeError(f"soffice exited early, code {proc.returncode}")
        try:
            return resolver.resolve(url)
        except Exception:  # NoConnectException until soffice listens
            time.sleep(0.5)
    raise TimeoutError("could not connect to soffice")


def update_all(doc, passes):
    """Update every index and refresh the fields. A second pass picks up page numbers the first update moved."""
    for _ in range(passes):
        indexes = doc.getDocumentIndexes()  # XDocumentIndexesSupplier
        for i in range(indexes.getCount()):  # XIndexAccess
            indexes.getByIndex(i).update()  # XDocumentIndex.update()
        doc.getTextFields().refresh()  # XTextFieldsSupplier -> XRefreshable


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("docx")
    parser.add_argument("pdf")
    parser.add_argument("--passes", type=int, default=2)
    args = parser.parse_args()
    src = pathlib.Path(args.docx).resolve()
    dst = pathlib.Path(args.pdf).resolve()
    dst.parent.mkdir(parents=True, exist_ok=True)

    pipe = f"thesis_lo_{os.getpid()}"
    with tempfile.TemporaryDirectory() as profile:  # a private profile, so a running LibreOffice cannot block us
        proc = subprocess.Popen([
            "soffice", "--headless", "--invisible", "--norestore", "--nolockcheck", "--nodefault", "--nologo",
            f"-env:UserInstallation={pathlib.Path(profile).as_uri()}",
            f"--accept=pipe,name={pipe};urp;",
        ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        try:
            ctx = connect(pipe, proc)
            desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
            doc = desktop.loadComponentFromURL(src.as_uri(), "_blank", 0, (pv("Hidden", True),))
            if doc is None:
                raise RuntimeError("loadComponentFromURL returned None")
            try:
                update_all(doc, args.passes)
                doc.storeToURL(dst.as_uri(), (pv("FilterName", "writer_pdf_Export"),))
            finally:
                doc.close(True)
            try:
                desktop.terminate()
            except Exception:
                pass
        finally:
            try:
                proc.wait(timeout=20)
            except subprocess.TimeoutExpired:
                proc.kill()
    if not dst.exists() or dst.stat().st_size == 0:
        sys.exit("PDF not produced")


if __name__ == "__main__":
    main()
```

Run: `python3 -m py_compile ci/docx_to_pdf_uno.py`
Expected: PASS（只检查语法，import uno 在这里不会执行）

- [ ] **Step 6: 写渲染测试的公共部分**

这个模块不叫 conftest，因为测试文件要 import 它，而仓库里已经有好几个 `conftest.py`。

写入 `tests/render/lo_convert.py`：

```python
"""Converting a .docx to a PDF with LibreOffice; the PDFs go to build/render/ where the CI jobs pick them up."""
import subprocess
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / "build" / "render"
UNO_SCRIPT = ROOT / "ci" / "docx_to_pdf_uno.py"
SYSTEM_PYTHON = "/usr/bin/python3"  # the one that has python3-uno


def convert_plain(soffice: str, docx: Path, pdf: Path) -> Path:
    """``soffice --convert-to pdf``: no index is updated. Used by the smoke tests, which need nothing else.

    Every call gets its own LibreOffice profile in a temporary folder: a profile that a former run left locked, or that
    a parallel run uses, would make soffice exit without writing anything."""
    pdf.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as profile:
        subprocess.run([soffice, "--headless", f"-env:UserInstallation={Path(profile).as_uri()}", "--convert-to", "pdf",
                        "--outdir", str(pdf.parent), str(docx)], check=True, capture_output=True, timeout=300)
    produced = pdf.parent / (docx.stem + ".pdf")
    if produced != pdf:
        produced.replace(pdf)
    return pdf


def convert_updated(docx: Path, pdf: Path) -> Path:
    """Python-UNO: update the contents and the lists, then export."""
    pdf.parent.mkdir(parents=True, exist_ok=True)
    subprocess.run([SYSTEM_PYTHON, str(UNO_SCRIPT), str(docx), str(pdf), "--passes", "2"],
                   check=True, capture_output=True, timeout=600)
    return pdf
```

写入 `tests/render/conftest.py`：

```python
"""Fixtures of the render tests: LibreOffice, the two sample documents and their PDFs."""
import json
import shutil
import sys
from pathlib import Path

import pymupdf
import pytest

from lo_convert import OUT, convert_updated


@pytest.fixture(scope="session")
def soffice() -> str:
    path = shutil.which("soffice")
    if path is None:
        pytest.skip("LibreOffice (soffice) is not installed here; the render tests run on CI")
    return path


@pytest.fixture(scope="session")
def markdown_docx(built_sample) -> Path:
    return built_sample[0] / "thesis.docx"


@pytest.fixture(scope="session")
def markdown_plans(built_sample):
    return built_sample[2].plans


@pytest.fixture(scope="session")
def word_build(tmp_path_factory, root, write_png):
    """The P3 compliant draft (content put right), analyzed, confirmed and built with both lists."""
    sys.path.insert(0, str(root / "tests" / "word_draft"))
    from clean_draft import fix_content
    from docx_samples import make_compliant_draft

    from thesis_format.analyze.docx_analyzer import analyze_docx
    from thesis_format.build.from_docx import build_from_docx
    from thesis_format.profile import load_profile

    work = tmp_path_factory.mktemp("render-draft")
    png = work / "fig.png"
    write_png(png, 120, 80)
    source = fix_content(make_compliant_draft(work / "draft.docx", png), work)
    structure = work / "structure.json"
    analyze_docx(source, structure)
    data = json.loads(structure.read_text(encoding="utf-8"))
    for block in data["blocks"]:  # the one block the analyzer is unsure about is a heading made only by font
        if block["confidence"] < 0.8:
            block.update(role="heading_3", confirmed=True)
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    return build_from_docx(structure, load_profile("bigc"), work / "out.docx", ["figures", "tables"], False)


@pytest.fixture(scope="session")
def markdown_pdf(soffice, markdown_docx):
    return pymupdf.open(convert_updated(markdown_docx, OUT / "markdown-sample.pdf"))


@pytest.fixture(scope="session")
def word_pdf(soffice, word_build):
    return pymupdf.open(convert_updated(word_build.path, OUT / "word-draft.pdf"))
```

- [ ] **Step 7: 写冒烟测试**

写入 `tests/render/test_render_smoke.py`：

```python
"""The first tests to turn green on CI: the documents convert, and the PDF holds the text. Nothing about layout."""
import pymupdf
import pytest

from lo_convert import OUT, convert_plain, convert_updated

pytestmark = pytest.mark.render


def text_of(pdf) -> str:
    with pymupdf.open(pdf) as doc:
        return "".join("".join(page.get_text("text").split()) for page in doc)


def test_smoke_plain_conversion_of_the_markdown_sample(soffice, markdown_docx):
    pdf = convert_plain(soffice, markdown_docx, OUT / "smoke-markdown.pdf")
    with pymupdf.open(pdf) as doc:
        assert doc.page_count >= 14  # 14 sections, each starts a page
    assert "摘要" in text_of(pdf) and "第1章引言" in text_of(pdf)


def test_smoke_plain_conversion_of_the_word_draft(soffice, word_build):
    pdf = convert_plain(soffice, word_build.path, OUT / "smoke-word.pdf")
    with pymupdf.open(pdf) as doc:
        assert doc.page_count >= 9
    assert "第1章" in text_of(pdf)


def test_smoke_the_uno_script_fills_the_contents(soffice, markdown_docx):
    pdf = convert_updated(markdown_docx, OUT / "smoke-uno.pdf")
    text = text_of(pdf)
    assert "请右键更新域以生成目录" not in text, "the contents field was not updated"
    assert "第1章引言" in text
```

- [ ] **Step 8: 写版式断言**

写入 `tests/render/test_render_layout.py`：

```python
"""Layout assertions on the LibreOffice rendering (a regression baseline, not a stand-in for Word or WPS).

Written without having seen LibreOffice's output: every threshold and every way of reading the PDF below is
"to be confirmed on the first CI run". Open the uploaded PDFs next to a failing assertion before changing it.
"""
import re

import pytest

from pdf_helpers import footer_number, header_right, horizontal_rules, pages_with, title_tops

pytestmark = pytest.mark.render

LEFT = "北京印刷学院硕士学位论文"
TITLE_TOLERANCE_PT = 2.5


def squeeze(texts):
    """Drop consecutive repeats: a part that spans several pages shows its header text once."""
    out = []
    for t in texts:
        if not out or out[-1] != t:
            out.append(t)
    return out


def check_page_numbers(doc):
    numbers = [footer_number(page) for page in doc]
    assert None not in numbers, f"pages without a readable page number: {[n + 1 for n, v in enumerate(numbers) if v is None]}"
    kinds = [kind for kind, _ in numbers]
    front = kinds.index("arabic")
    assert set(kinds[:front]) == {"roman"} and set(kinds[front:]) == {"arabic"}, kinds
    assert [v for _, v in numbers[:front]] == list(range(1, front + 1))  # I, II, III ...
    assert [v for _, v in numbers[front:]] == list(range(1, len(numbers) - front + 1))  # 1, 2, 3 ...
    return front


def check_headers(doc, plans):
    rights = [header_right(page, LEFT) for page in doc]
    assert None not in rights, f"pages without the school header: {[n + 1 for n, v in enumerate(rights) if v is None]}"
    assert squeeze(rights) == squeeze([plan.header_right.replace(" ", "") for plan in plans])


def check_chapter_titles(doc, minimum):
    tops = title_tops(doc)
    assert len(tops) >= minimum, tops
    assert len({page for page, _ in tops}) == len(tops)  # every chapter starts its own page
    heights = [y for _, y in tops]
    assert max(heights) - min(heights) <= TITLE_TOLERANCE_PT, tops


def test_markdown_page_numbers(markdown_pdf):
    front = check_page_numbers(markdown_pdf)
    assert front >= 6  # abstract, abstract in English, contents, two lists, symbols
    assert title_tops(markdown_pdf)[0][0] == front  # chapter 1 is the first page with an Arabic number


def test_markdown_headers_follow_the_sections(markdown_pdf, markdown_plans):
    check_headers(markdown_pdf, markdown_plans)


def test_markdown_chapter_titles_start_at_the_same_height(markdown_pdf):
    check_chapter_titles(markdown_pdf, 4)


def test_markdown_contents_and_lists_are_filled(markdown_pdf):
    contents = [p for p in markdown_pdf if header_right(p, LEFT) == "目录"]
    text = "".join("".join(p.get_text("text").split()) for p in contents)
    assert "请右键更新域以生成目录" not in text
    assert "第1章" in text and "引言" in text and re.search(r"\d", text)
    figures = "".join("".join(p.get_text("text").split()) for p in markdown_pdf if header_right(p, LEFT) == "图清单")
    assert "请右键更新域以生成清单" not in figures and "图1-1" in figures


def test_markdown_three_line_table_rules(markdown_pdf):
    body = [n for n in pages_with(markdown_pdf, "表3-1数据集") if header_right(markdown_pdf[n], LEFT) == "实验与分析"]
    assert body, "the caption of 表3-1 was not found on a page of the chapter"
    page = markdown_pdf[body[0]]
    caption_y = page.search_for("表3-1")[0].y0
    below = [thickness for y, thickness in horizontal_rules(page) if y > caption_y]
    assert len(below) >= 3
    assert below[:3] == pytest.approx([1.5, 0.75, 1.5], abs=0.3)  # top, header and bottom rule


def test_markdown_both_declarations_are_on_the_last_page(markdown_pdf):
    last = "".join(markdown_pdf[-1].get_text("text").split())
    assert "独创性声明" in last and "学位论文授权使用声明" in last and "导师签名" in last
    assert pages_with(markdown_pdf, "导师签名") == [markdown_pdf.page_count - 1]


def test_markdown_fonts_are_the_mapped_open_fonts(markdown_pdf):
    names = {font[3] for page in markdown_pdf for font in page.get_fonts()}
    for expected in ("NotoSerifCJK", "NotoSansCJK", "LiberationSerif"):
        assert any(expected in name for name in names), (expected, sorted(names))


def test_markdown_formulas_use_a_math_font(markdown_pdf):
    """The formulas are set in Cambria Math, which ci/fonts.conf maps to Latin Modern Math. A text font in its place
    (Liberation Serif, say) would set the formulas without the math tables and change their layout."""
    names = {font[3].lower() for page in markdown_pdf for font in page.get_fonts()}
    assert any("latinmodern" in name or "lmmath" in name for name in names), sorted(names)


def test_word_page_numbers(word_pdf):
    check_page_numbers(word_pdf)


def test_word_headers_follow_the_sections(word_pdf, word_build):
    check_headers(word_pdf, word_build.plans)


def test_word_chapter_titles_start_at_the_same_height(word_pdf):
    check_chapter_titles(word_pdf, 2)
```

Run: `uv run pytest tests/render -q`
Expected: PASS，输出含 `6 passed`（只有 `test_pdf_helpers.py` 的 6 个；`render` 标记的测试默认不选）

Run: `uv run pytest tests/render -m render -q`
Expected: PASS，输出含 `skipped`（本机没有 `soffice`，渲染测试全部 skip；这一步证明 fixture 和导入没有错误，不证明断言对）

- [ ] **Step 9: 提交**

提交：

```bash
git add ci tests/render
git commit -q -m "test(render): LibreOffice smoke tests and layout assertions on the PDF, CI only" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 16: 新学校的验收测试、README、CONTRIBUTING

**Files:**
- Test: `tests/test_school_profiles.py`
- Create: `README.md`（覆盖 Task 12 的占位）
- Create: `CONTRIBUTING.md`
- Modify: `tests/test_packaging.py`（加一条断言）
- Test: `tests/test_docs.py`

设计 §5 说「新学校的贡献流程：复制 `schools/bigc/`，改配置，跑 `pytest`。测试会用通用的示例论文为每份配置生成文档，再做一次检查，要求零错误」。这个测试到现在还没有写，这里补上：对 `schools/` 下每一份配置，用示例论文 build 一份文档，再用同一份配置 `check`，错误数必须是 0；另有一条先检查配置结构和示例、`check` 的依赖是否兼容（编号格式要同时有章号和序号、章名格式要能被 `check` 认出来、清单和声明页的结构），不兼容时报出具体是哪个字段，而不是在 build 里报一个看不懂的错。

- [ ] **Step 1: 写测试**

写入 `tests/test_school_profiles.py`：

```python
import shutil
from pathlib import Path

import pytest

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.markdown_analyzer import analyze_markdown
from thesis_format.build.from_markdown import build_from_markdown
from thesis_format.check.runner import run_check
from thesis_format.profile import load_profile

SCHOOLS = sorted(p.parent for p in (Path(__file__).resolve().parents[1] / "schools").glob("*/profile.yaml"))


@pytest.mark.parametrize("school", SCHOOLS, ids=lambda p: p.name)
def test_the_sample_thesis_built_with_a_profile_checks_without_errors(school, tmp_path, root, make_figures):
    """What a contributor of a new school has to make pass: build the sample with the profile, check with the profile."""
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    profile = load_profile(school / "profile.yaml")
    analyze_markdown(tmp_path / "thesis.md", tmp_path / "structure.json")
    result = build_from_markdown(tmp_path / "structure.json", profile, tmp_path / "out.docx")
    assert result.problems == []
    report = run_check(tmp_path / "out.docx", profile)
    assert report.errors == 0, report.markdown()


@pytest.mark.parametrize("school", SCHOOLS, ids=lambda p: p.name)
def test_the_profile_has_what_the_sample_and_the_check_depend_on(school):
    """The configuration the sample thesis and ``check`` rely on, with a message that names the field.

    The sample uses an abstract and keywords in two languages, a symbol list, figure and table lists, equations,
    footnotes, an appendix and the declaration page. ``check`` finds the chapters by the pattern "第N章": a school whose
    chapter format is different (an English "Chapter N") is not covered, because the page number, the header and the
    numbering checks would not find the first chapter; ``analyze`` and ``build`` do not have that limit.
    """
    profile = load_profile(school / "profile.yaml")
    for key in ("figure", "table", "equation"):
        fmt = getattr(profile.numbering, key)
        assert "{chapter}" in fmt and "{n}" in fmt, f"numbering.{key} = {fmt!r}: the sample numbers per chapter, use {{chapter}} and {{n}}"
    assert "{letter}" in profile.numbering.appendix, "numbering.appendix needs {letter}"
    assert pat.CHAPTER_RE.match(profile.numbering.chapter.format(n=1)), (
        f"numbering.chapter = {profile.numbering.chapter!r}: check recognizes chapters as 第N章 only (thesis_format/analyze/docx_patterns.py)")
    assert {"symbols", "figures", "tables"} <= set(profile.front_order), "front_order has to list symbols, figures and tables"
    assert profile.declaration is not None and profile.declaration.fragments[0].kind == "title", (
        "the declaration has to start with a title")


def test_there_is_at_least_the_first_school():
    assert "bigc" in [p.name for p in SCHOOLS]
```

在 `tests/test_packaging.py` 中，把：

```python
    assert "thesis_format/check/runner.py" in names
```

替换为：

```python
    assert "thesis_format/check/runner.py" in names
    assert "thesis_format/build/from_docx.py" in names  # a .gitignore line such as "build/" would silently drop this package
```

Run: `uv run pytest tests/test_school_profiles.py tests/test_packaging.py -q`
Expected: PASS，输出含 `passed`

- [ ] **Step 2: 写 README.md**

写入 `README.md`：

````markdown
# thesis-format

把学位论文排成学校要求的 Word 格式，再检查一遍。输入可以是 Markdown，也可以是一份格式很乱的 Word 初稿；输出是一份新的 `.docx`，原文件不会被改。程序是确定的：同一份输入，每次输出一样，不受用的是哪个 AI 模型影响。AI agent 只负责识别结构、跟你确认（见 [skill/SKILL.md](skill/SKILL.md)）。

目前支持：北京印刷学院（bigc）硕士学位论文（专业学位）。其他学校只要在现有功能范围内，贡献一份配置就能加进来，见下面「贡献新学校」。

## 功能

- 排版：摘要和 ABSTRACT、目录和图表清单、一到三级标题、正文、图题、表题、三线表、公式和编号、脚注、结论、参考文献（悬挂缩进按编号位数）、附录、致谢、声明页；页面设置、分节、页眉、页码。
- Word 初稿：在原文件的副本上改，保留图片、表格、公式（含 MathType）、超链接、脚注、批注。图、表、公式按章重新编号，正文里的引用同步改，每一处改动都列在报告里。
- 检查（`check`，可检查任何 `.docx`）：格式（逐段读出实际生效的格式，和学校配置比）、引用（首次引用顺序连续、有没有对上参考文献列表、标题里有没有引用、有没有设成上标）、图表公式编号（按章连续、格式、正文引用的编号存在、图表出现前有提示）、残留的占位文字、声明页原文、本机有没有宋体黑体。报告分「错误」「警告」「需人工核对」三级。
- 不做：封面、题名页；处理修订（有修订时停下来，请你先在 WPS 或 Word 里接受或拒绝）；续表；参考文献著录格式检查；BibTeX、Zotero。

## 安装

需要 Python 3.10 以上。还没有发布到 PyPI，先从仓库安装（仓库地址待确认）：

```bash
uv tool install git+https://github.com/Flechazo-ran/thesis-format
thesis-format --version
```

## 快速上手

### 路径一：Markdown

```bash
thesis-format format 论文.md --school bigc
```

输出 `论文_排版.docx`、`论文_排版.structure.json` 和报告 `论文_排版.check.md`，都在原文件旁边。Markdown 的写法见 [examples/bigc-sample/thesis.md](examples/bigc-sample/thesis.md)：文件开头写摘要和关键词，`#`、`##`、`###` 是一到三级标题（不用手写编号），图用 `![图题](路径){#fig:id}`，正文里用 `[@fig:id]` 引用。

### 路径二：Word 初稿

```bash
thesis-format analyze 初稿.docx -o structure.json   # 识别每一块是什么
# 程序列出「没把握」的块；你来决定它们的角色，改 structure.json 里的 role，并把 confirmed 设为 true
thesis-format build structure.json --school bigc -o 初稿_排版.docx
thesis-format check 初稿_排版.docx --school bigc -o 报告.md
```

没有「没把握」的块时，`thesis-format format 初稿.docx --school bigc` 一步走完；有的话它停在 analyze 之后（退出码 3），确认后再运行同一条命令。只排部分章节时用 `build --partial`：缺的摘要、参考文献等只给警告，不补红字占位。

### 排完之后你要做的事

1. 在 WPS 或 Word 里打开，全选后按 F9 更新域：目录和图表清单选「更新整个目录」，目录要更新两次。
2. 逐条看报告里的「需人工核对」，尤其是行数多的表格（跨页的要手动加「（续表）」）。
3. 红字占位要补写，补完重新排版；标红的 LaTeX 公式要在 WPS 里手动输入。
4. 最终的 PDF 最好在装有学校要求字体（宋体、黑体）的电脑上导出。

## 命令

| 命令 | 作用 |
|---|---|
| `thesis-format analyze <输入> -o structure.json` | 识别每一块的角色（置信度低于 0.8 的要人工确认） |
| `thesis-format build structure.json --school bigc -o 输出.docx [--lists figures,tables,symbols] [--partial]` | 生成排版副本；有未确认的低置信度块时拒绝运行 |
| `thesis-format check <任意.docx> --school bigc [--structure structure.json] [-o 报告.md]` | 检查，有错误时退出码为 1 |
| `thesis-format format <输入> --school bigc [-o 输出.docx] [--lists …] [--partial]` | 依次执行 analyze、build、check；有未确认的块时停下（退出码 3） |

## 给 AI agent 用

[skill/SKILL.md](skill/SKILL.md) 写了 agent 的工作流程和硬性约束（不改原文件、不手改 XML、格式只以模板为准、不替你决定低置信度块的角色）。

- Claude Code：`mkdir -p ~/.claude/skills && ln -s "$(pwd)/skill" ~/.claude/skills/thesis-format`
- Codex：`mkdir -p ~/.agents/skills && ln -s "$(pwd)/skill" ~/.agents/skills/thesis-format`，没有识别时在 `AGENTS.md` 里写一句「论文排版任务先读 `~/.agents/skills/thesis-format/SKILL.md`」。Codex 这一部分（符号链接放进 `~/.agents/skills/`、`skill/agents/openai.yaml`）是照官方文档写的，**未实测**。

## 贡献新学校

一所学校、一种学位类型对应一份配置，不需要改代码（超出现有功能范围的，比如奇偶页不同页眉、双语目录，要加代码）。

1. 复制 `schools/bigc/` 为 `schools/<学校名>/`。
2. 改 `profile.yaml`（页面、字体、各种样式、编号格式、目录、页眉页码）和 `declaration.yaml`（声明页原文）。字号可以写号数（小四）或磅，长度可以写 mm、cm、pt、字符；写错的键会报错并指出行号。
3. 运行 `uv run pytest`：测试会用示例论文按你的配置生成文档，再用同一份配置检查，要求零错误。
4. 提交说明和规矩见 [CONTRIBUTING.md](CONTRIBUTING.md)。

## 已知限制

- **LibreOffice 渲染只是回归基线，不能代替 Word 和 WPS 的人工验收。** GitHub Actions 用 LibreOffice 加开源字体（Noto CJK）把示例转成 PDF，检查页码、页眉、章标题位置、目录、三线表线宽、声明页同页。LibreOffice 的排版和 Word、WPS 不完全一样，字体也不是宋体黑体。
- 人工验收只在 WPS（macOS）里做过，**没有在 Word 里验证过**。验收记录在 [docs/reports/](docs/reports/)。
- 还没有用真实文件验证的项：图片和超宽图片的处理；MathType 公式的显示和能否编辑；Word 公式和公式编号；脚注、批注、超链接、文本框；长表跨页时的重复表头；紧挨着的两个超宽公式；编号「（10-12）」在右列里是否放得下；目录很长时分节、页眉、页码是否保持。
- 目录是域生成的，条目照抄正文标题，所以编号和标题之间是两个空格；学校模板的目录是手打的，只空一格。
- `check` 解析格式时，加粗、斜体在样式链上按普通覆盖处理（Word 是异或）；表格条件样式、自动编号带来的缩进读不出来，报告里标「未判定」，不算错误。
- 「续表」程序不生成。LaTeX 公式转不了的，保留原文并标红。
- 声明页原文来自学校模板，能否公开见仓库发布前的确认（待定）。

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

`thesis-format` formats a Chinese degree thesis into a school-compliant Word (`.docx`) file from Markdown or from a messy Word draft, and checks the result (formats, citations, figure/table/equation numbers, left-over placeholders, the declaration text). It never modifies the input file. The layout is produced by a deterministic program, so the output does not depend on which AI model drives it; an agent only identifies the structure and asks you to confirm uncertain parts (see `skill/SKILL.md`, which works with Claude Code and Codex). Only Beijing Institute of Graphic Communication (`bigc`, master's thesis, professional degree) is supported so far; another school needs a profile (`schools/<name>/profile.yaml`), see "贡献新学校" above. Requires Python 3.10+.

Quick start: `thesis-format format thesis.md --school bigc`, or for a Word draft `thesis-format analyze`, confirm the uncertain blocks in `structure.json`, then `thesis-format build` and `thesis-format check`. After formatting, open the file in WPS or Word and update the fields (select all, press F9) to fill in the table of contents.

Limits: the LibreOffice rendering in CI is only a regression baseline and does not replace checking the file by hand in Word or WPS; manual acceptance has been done in WPS on macOS only. The repository URL in the package metadata is a placeholder until the repository is published.
````

- [ ] **Step 3: 写 CONTRIBUTING.md**

写入 `CONTRIBUTING.md`：

````markdown
# 贡献指南

## 新增一所学校

不改代码，只加一份配置（超出现有功能范围的格式要求另说，需要先开 issue 讨论）：

1. 复制 `schools/bigc/` 为 `schools/<学校名>/`，目录名用小写拼音或英文缩写。
2. 改 `profile.yaml`：页面、字体、页眉页码、各种样式、编号格式、目录、前后部分的顺序。每个参数在注释里写明出处（学校规范的第几条或模板的哪一页）。**规范和模板文字说明里写了的，以它们为准；没写的，按学位论文的一般格式，并在注释里说明。**
3. 改 `declaration.yaml`：声明页原文，逐字照学校提供的文本，不要改写。
4. 运行 `uv run pytest`。`tests/test_school_profiles.py` 会用示例论文按你的配置生成文档，再用同一份配置检查，错误数必须是 0。
5. 在 WPS 或 Word 里打开生成的文档，更新域，对照学校规范看一遍，在拉取请求里写清楚核对了什么。

## 不要提交的东西

- 学校的规范、模板原件、国家标准的 PDF 或 Word 文件，有版权。`.gitignore` 已经排除了常见的位置，`tests/test_repo_boundary.py` 会拦住已提交的 `.docx`、`.doc`、`.pdf`。
- 你自己的论文初稿和排版结果。
- 密码、令牌。

## 开发

```bash
uv sync
uv run pytest
```

- 测试用的 docx 由代码生成，不提交二进制文件。
- 渲染测试（`pytest -m render`）需要 LibreOffice 和开源中文字体，本机一般没有，只在 CI 里跑。
- 改了格式规则，要同时说明依据，并让 `check` 对 `build` 生成的文档仍然零错误。

## 提交说明

英文，Conventional Commits 格式：`feat(check): …`、`fix(build): …`、`docs: …`、`test: …`、`chore: …`、`ci: …`。一次提交做一件事。
````

- [ ] **Step 4: 写文档的测试**

写入 `tests/test_docs.py`：

```python
import re
from pathlib import Path

from thesis_format.cli import build_parser

ROOT = Path(__file__).resolve().parents[1]
README = (ROOT / "README.md").read_text(encoding="utf-8")


def test_readme_has_the_sections_and_the_english_summary():
    for heading in ("## 功能", "## 安装", "## 快速上手", "## 命令", "## 贡献新学校", "## 已知限制", "## English"):
        assert heading in README, heading
    assert "不能代替 Word 和 WPS 的人工验收" in README
    assert "没有在 Word 里验证过" in README
    assert "未实测" in README  # the Codex part


def test_readme_links_point_at_files_that_exist():
    prose = re.sub(r"`[^`]*`", "", re.sub(r"```.*?```", "", README, flags=re.S))  # code samples are no links
    links = [m for m in re.findall(r"\]\(([^)]+)\)", prose) if not m.startswith(("http", "#"))]
    assert {"skill/SKILL.md", "CONTRIBUTING.md", "LICENSE"} <= set(links)
    for link in links:
        assert (ROOT / link).exists(), link


def test_every_command_in_the_readme_exists():
    parser_commands = set(build_parser()._subparsers._group_actions[0].choices)
    used = set(re.findall(r"thesis-format ([a-z]+)", README))
    assert {"analyze", "build", "check", "format"} <= used <= parser_commands
    for flag in ("--partial", "--lists", "--structure", "--school"):
        assert flag in README, flag


def test_contributing_says_how_to_add_a_school_and_what_not_to_commit():
    text = (ROOT / "CONTRIBUTING.md").read_text(encoding="utf-8")
    for needle in ("schools/bigc/", "declaration.yaml", "uv run pytest", "Conventional Commits", "不要提交", ".docx"):
        assert needle in text, needle


def test_license_and_metadata_agree():
    license_text = (ROOT / "LICENSE").read_text(encoding="utf-8")
    assert license_text.startswith("MIT License") and "Copyright (c) 2026 Flechazo-ran" in license_text
```

Run: `uv run pytest tests/test_docs.py tests/test_school_profiles.py tests/test_packaging.py -q`
Expected: PASS，输出含 `passed`

- [ ] **Step 5: 提交**

提交：

```bash
git add README.md CONTRIBUTING.md tests
git commit -q -m "docs: README, CONTRIBUTING and the acceptance test for school profiles" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 17: 最终验证和人工检查点

**Files:** 不改仓库文件，除非用户在检查点选了「声明页原文改成用户自己提供」（做法在 Step 5）。

**这一步不推送，也不创建 GitHub 仓库。** 推送是用户确认之后另外做的事。

- [ ] **Step 1: 全量测试，三个 Python 版本**

Run: `uv run pytest -q`
Expected: PASS，输出含 `passed`

Run: `OOXML_XSD_DIR=<临时目录>/ooxml-xsd-p4 uv run pytest -q`
Expected: PASS，输出含 `passed`（schema 测试不再 skip；目录 `<临时目录>/ooxml-xsd-p4` 是 Task 14 的 `fetch_xsd.py` 下载的）

Run: `UV_PROJECT_ENVIRONMENT=<临时目录>/venv310 uv run --python 3.10 pytest -q`
Expected: PASS，输出含 `passed`

Run: `UV_PROJECT_ENVIRONMENT=<临时目录>/venv313 uv run --python 3.13 pytest -q`
Expected: PASS，输出含 `passed`

（3.11、3.12 由 CI 的矩阵覆盖；`uv run --python` 第一次用某个版本时会下载解释器，需要网络。）

- [ ] **Step 2: 用真实初稿跑一遍 check（只在 `trial/draft.docx` 存在时做；私人文件，只在本机，不进仓库）**

`trial/` 是用户本机的私人目录，在 `.gitignore` 里，别人的克隆里没有。下面的命令先判断文件在不在，不在就跳过这一步，不算失败。所有输出放在 `/tmp`，报告里有初稿的内容，**不要提交、不要贴进任何仓库文件**。

```bash
if [ -f trial/draft.docx ] && [ -f trial/structure.json ]; then
  cp trial/draft.docx <临时目录>/p4-draft.docx
  uv run thesis-format check <临时目录>/p4-draft.docx --school bigc --structure trial/structure.json -o <临时目录>/p4-draft.check.md
  uv run thesis-format build trial/structure.json --school bigc -o <临时目录>/p4-built.docx
  uv run thesis-format check <临时目录>/p4-built.docx --school bigc -o <临时目录>/p4-built.check.md
else
  echo "trial/draft.docx 或 trial/structure.json 不存在：没有用户提供的真实初稿，跳过这一步"
fi
```

预期（取决于初稿，不是断言）：

- 第一条是原始初稿，没排版过，`check` 退出码是 1，报告里是大量格式错误（字号、行距、缩进、标题样式、三线表的线、编号），按「角色 + 问题」合并成几十条；
- 第二条 build 成功；第三条是排版后的文件，格式、三线表、页眉页码的错误应该是 0；剩下的是**内容**问题：引用顺序、正文里引用了不存在的图表编号、补过占位的部分（摘要、致谢等）还留着红字。
- 把两份报告里「错误、警告、需人工核对」各有几条、错误的前 10 条告诉用户。

- [ ] **Step 3: 工作流语法检查**

Run: `actionlint .github/workflows/ci.yml`
Expected: PASS，没有输出，退出码 0

- [ ] **Step 4: 人工检查点（停下来等用户，四件事）**

下面四项都由用户决定，没有用户的答复不要往下做。**不要推送。** 另外有两条**门槛**（写在这里，是因为它们决定「发布」这个词能不能用）：

- **门槛一：推送后的第一次 CI 里，`render-smoke` 必须是绿的。** 它是渲染这一块能不能信的最低证据：LibreOffice 能转、文字没有变成方块、UNO 脚本能连上并更新目录。它红了，先修它，不要往下看别的。
- **门槛二：`render` 的版式断言要对着 artifact 里的 PDF 逐条核对完，才能去掉 `continue-on-error`。** 在那之前，`render` 的结果（红或绿）都不能当发布门禁，也不能写成「CI 验证了版式」。

**① 核对 check 的误报和漏报**（用户在 WPS 里，对着 Step 2 的两份报告和 `<临时目录>/p4-built.docx`）：

- 打开 `<临时目录>/p4-built.docx`，全选、按 F9 更新域。再打开 `<临时目录>/p4-built.check.md`，从「错误」里挑 5 条，用报告里的「第 N 块」找到那一处（块号是正文里段落和表格的序号，括号里是章名和这一块开头的字），看是不是真问题。
- 重点看这几类是否误报：「正文里引用了「图N」，文档里没有这个编号」（初稿里写着「图N占位」之类的占位说明文字时，会被当成对图的引用）；「文献 [k] 第一次被引用的位置晚于 [m]」（一次跳号会带出一串，要看是不是同一个原因）；「三线表的表头线以外还有横线」（有纵向合并的表）。
- 再从排版后的文件里自己找 3 处格式不对的地方，看报告有没有报出来（漏报）。
- 用户答复：误报哪几条、漏报哪几条。误报要改规则，漏报要补规则，各写成一个新任务。

**② 声明页原文怎么处理**（设计 §11：开源前要确认原文能不能公开）：

现在 `schools/bigc/declaration.yaml` 是学校模板里的声明原文，已经在仓库里了。两种做法：

- **A. 公开原文。**
  1. 不改代码。
  2. 在 `README.md` 的「已知限制」里把最后一条改成：「声明页原文来自学校模板，版权属学校，随仓库公开只是为了方便使用；学校要求撤下时会删除。」
- **B. 不公开原文，改成用户自己提供。** 计划作者在临时克隆里照下面的步骤做过一遍，改完 `uv run pytest` 是 `1073 passed`：
  1. 重命名并把三个长段落换成占位：

     ```bash
     git mv schools/bigc/declaration.yaml schools/bigc/declaration.example.yaml
     python3 - <<'PY'
     p = "schools/bigc/declaration.example.yaml"
     lines = open(p, encoding="utf-8").read().split("\n")
     out, i = [], 0
     while i < len(lines):
         if lines[i].strip() == "- kind: para" and lines[i + 1].strip().startswith("text:") and len(lines[i + 1]) > 60:
             out += [lines[i], "    text: 【请用学校提供的声明原文替换这一段，见 README】"]
             i += 2
         else:
             out.append(lines[i])
             i += 1
     text = "\n".join(out).replace(
         "# Declaration page, copied from the school template (spec 3.9 / 4.11). Do not edit the wording.",
         "# Structure of the declaration page. The long paragraphs are placeholders: the school's wording is not published with this\n"
         "# repository. Copy this folder, put the school's text in, and point declaration_file at your copy (see the README).")
     open(p, "w", encoding="utf-8").write(text)
     PY
     ```

     标题、签名行、「特此声明。」这类短句和排版结构原样保留，所以声明页的版式、目录里的合并条目、「两个声明同页」都不变。
  2. `schools/bigc/profile.yaml` 里 `declaration_file: declaration.yaml` 改成 `declaration_file: declaration.example.yaml`。
  3. 改测试里写死的文件名和原文（五处）：`tests/test_profile.py` 里所有 `"declaration.yaml"` 换成 `"declaration.example.yaml"`；`tests/test_packaging.py` 里的 `schools/bigc/declaration.yaml` 换成 `schools/bigc/declaration.example.yaml`；`tests/word_draft/test_build_docx.py` 里的 `assert "这是一段测试用的声明文字" in everything` 换成 `assert "请用学校提供的声明原文替换这一段" in everything`。
  4. 用户自己的用法（写进 README 的「快速上手」前面）：从学校拿到声明原文后，复制 `schools/bigc/` 到自己的目录，把原文填进 `declaration.yaml`（可以从 `declaration.example.yaml` 复制改名，保留 `kind`、`tabs`、`space_before`），把 `profile.yaml` 里的 `declaration_file` 改成 `declaration.yaml`，之后每条命令用 `--school 自己的目录/profile.yaml`。计划作者用这个办法试过 `format`，结果是「错误 0 条」。
  5. `README.md` 的「已知限制」最后一条改成：「仓库里的声明页只有结构，原文要自己从学校拿并填进配置（见快速上手）；没有填的话生成的声明页里是占位句。」
  6. 改完重新跑相关测试、打包测试和全量测试，**都要通过**，再往下走：

     ```bash
     uv run pytest tests/test_profile.py tests/test_packaging.py tests/test_school_profiles.py tests/test_docs.py tests/word_draft/test_build_docx.py -q
     uv run pytest -q
     OOXML_XSD_DIR=<临时目录>/ooxml-xsd-p4 uv run pytest -q
     ```

     打包测试会把改后的 wheel 装进临时虚拟环境再跑一次 `check`，并检查 wheel 里有 `schools/bigc/declaration.example.yaml`。
  7. 已经提交过的原文仍在 git 历史里。真要从历史里删，要重写历史（`git filter-repo`），那是破坏性操作，由用户决定，做之前先备份；如果仓库还没有推送过，最简单的是推送前从当前内容重新做一次初始提交。

**③ 用户确认 README**：把 `README.md` 从头读一遍，看「已知限制」、安装地址、命令说明，要改的地方直接告诉我。

**④ 推送的时机和仓库名**：

- 仓库名和地址：`pyproject.toml` 里是占位的 `https://github.com/Flechazo-ran/thesis-format`，`README.md`、`skill/SKILL.md` 里的安装命令也用了它。用户定了仓库名之后，三处一起改。
- 发布前再确认一次：`docs/` 里要不要一起发布。`docs/reports/p3-manual-check.md` 里写了用户私人初稿的文件名，如果 `docs/` 要发布，先把那两处改成泛称；`docs/plans/` 和 `docs/specs/` 是内部的设计和计划，是否公开由用户定。
- 版本号：`pyproject.toml` 里现在是 `0.1.0`。
- **Codex 的两处没有实测**：`skill/agents/openai.yaml` 能不能被 Codex 加载、符号链接放进 `~/.agents/skills/` 能不能被识别。SKILL.md 和 README 里都写了「未实测」；发布前要么在 Codex 里试一次，要么保留这个说明，不要把它写成已确认的行为。
- `ci.yml` 里 action 的 SHA 对应的版本（checkout v7.0.1、upload-artifact v7.0.2、setup-uv v10.4.2）是 2026-12-07 查的，推送前用 `git ls-remote` 再看一眼有没有更新的安全版本。

用户答复完以上四项，再决定要不要推送。

- [ ] **Step 5: 推送之后第一次 CI 运行，要看什么（用户推送以后才做）**

1. `test`（Python 3.10～3.13 矩阵）、`schema` 应该直接是绿的；`schema` 失败先看 `fetch_xsd.py` 的输出（下载失败、SHA-256 不一致）；`uv sync --locked` 失败说明 `uv.lock` 过期了，运行 `uv lock` 再提交。
2. **`render-smoke` 必须是绿的（门槛一）**：没绿就看它的日志和上传的 PDF。三条冒烟测试分别验证「LibreOffice 能转」「文字没有变成方块」「UNO 脚本能连上 soffice 并更新目录」。最容易出问题的是 UNO 脚本（`/usr/bin/python3` 里 `import uno`、`--accept=pipe` 的连接、`getDocumentIndexes()`）。
3. `render-smoke` 绿了以后看 `render`（它允许失败）：下载 `render-pdf` 这个 artifact，**对着每条断言看 PDF**（门槛二），再决定是改断言还是 build 真有问题。没法提前确认的地方：页脚页码能不能读出来、三线表的线在 PDF 里是描边还是填充矩形、目录更新两遍后页数是否稳定、`Cambria Math` 有没有变成 Latin Modern Math、嵌入的字体名。
4. 每条断言都核对过、`render` 连续通过以后，才删掉 `.github/workflows/ci.yml` 里 `render` job 的 `continue-on-error: true` 和它上面的注释，同时改 `tests/test_ci_workflow.py` 里 `test_jobs_and_their_gates` 对应的那一条断言。在这之前，不要把 `render` 加进分支保护的必需检查。

---

## 自检（写完计划后对照需求逐条核对）

**需求覆盖：**

| 需求 | 在哪个任务 |
|---|---|
| `check` 格式：直接格式 → 样式 → basedOn → docDefaults，字符样式、主题字体 | Task 2、4 |
| 位置精确到段落和所在章节；角色来源（`structure.json` 或自动识别）；低置信度降为警告；「未判定」 | Task 3、4（`Block.where`、`low_confidence`、`unresolved`） |
| 引用：首次引用顺序、列表对照、标题里的引用、上标、超出条数 | Task 6 |
| 编号：按章连续、重复、跳号、格式、引用的编号存在、图表出现前的提示 | Task 7 |
| 残留占位（`PLACEHOLDERS`）、声明页逐字比对 | Task 8 |
| 环境：宋体黑体（`system_profiler`、`fc-list`，查不到给警告） | Task 8 |
| 需人工核对：续表、物理量斜体、术语、长章名页眉、目录更新、MathType 宽度 | Task 5（长章名）、Task 8（其余） |
| 三级 Markdown 报告、输出到文件或标准输出、有错误退出码为 1 | Task 1、9 |
| build 的结果零错误；问题样本只报指定的几条且次数对 | Task 10 |
| `format`：analyze → build → check，有低置信度块时停在 analyze 之后 | Task 11 |
| `skill/SKILL.md`：流程、硬性约束、无格式参数、安装和调用、Claude Code 和 Codex、description | Task 13 |
| CI：Python 3.10～3.13 矩阵；XSD 的 URL、许可、下载；LibreOffice 加开源字体；PyMuPDF 断言；UNO 更新目录；本机不跑、用标记控制；先冒烟再断言 | Task 14、15 |
| LibreOffice 只是回归基线，不能代替 Word、WPS：写进 README 和报告 | Task 16（README）、Task 15、本计划「验证过什么」 |
| README、LICENSE（MIT、2026、git 配置的 user.name）、CONTRIBUTING、pyproject 元数据（urls 是占位） | Task 12、16 |
| 仓库边界：三类路径被忽略；防止提交的测试；声明页原文两种做法 | Task 12、17 |
| 最后一个任务是人工检查点（四项）；不推送 | Task 17 |

**没有做的（有意的，写明原因）：**

- 低置信度降级只用在格式检查上。引用和编号检查不降级，因为它们看的是文字内容，不依赖段落角色是不是认对了。
- 颜色、下划线、荧光笔、底纹不检查，profile 里没有对应的配置。
- `format` 在 build 之后检查生成的文件，不把 `structure.json` 传给 `check`（它对不上生成的文件）。
- 「长章名」只按 profile 里的 `max_right_chars` 判断，不测量渲染后的宽度（宽度只有渲染后才知道，已放进需人工核对）。

**占位符扫描：** 计划里没有「TBD」「TODO」「以后再写」；每个代码步骤都有完整代码，每个命令都有预期结果。README 里的「待确认」「待定」是写给读者的内容（仓库地址和声明页原文的处理），不是计划的占位。

**类型和名称一致性：** `Finding`、`Report.add/of/codes/errors/mark_undetermined/summary/markdown`（Task 1）在后面所有规则里同名使用；`Context`、`Block`（`index`、`role`、`text`、`where`、`low_confidence`、`in_appendix`、`section`、`paragraphs()`）（Task 3）、`Resolver.paragraph_format/run_format/table_borders`（Task 2）、`run_check(path, profile, structure_path=None, fonts_probe=None)`（Task 9）在后面任务里的调用和定义一致。这一点由重放保证：每个任务的测试都用到前面任务的代码，全部通过。

## 执行方式

计划写完，保存在 `docs/plans/2026-12-06-p4-check-skill-ci.md`。两种执行方式：

1. **Subagent-Driven（推荐）**：每个任务派一个新的 subagent，任务之间审核。
2. **Inline Execution**：在当前会话里用 executing-plans 分批执行，批与批之间停下来检查。

不管哪种，Task 17 的人工检查点必须停下来等用户。
