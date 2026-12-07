# P1：项目骨架与 LaTeX 转 Word 公式可行性验证 Implementation Plan

> 项目已更名为排版狗（paiban-gou），本文写于更名前，文中的 thesis-format 指的就是它。

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 建好 thesis-format 的 Python 项目骨架，写出 `latex_to_omml()`，用 34 个机械、控制类论文常见的公式（原定 30 个，评审后补了 4 个）验证「LaTeX 转 Word 公式」能不能自研，并产出一份验证报告，由它决定要不要启用 `--math-fallback image`。

**Architecture:** 两步转换。`latex2mathml` 先把 LaTeX 转成 MathML，再由本仓库的映射把 MathML 转成 OMML 元素 `m:oMath`（lxml 元素）。映射按「兄弟节点序列」处理，用一串规则函数（合并正体字母、大算符、函数名、矩阵括号）认领相邻节点，其余节点按标签一对一转换。遇到无法忠实转换的节点就抛 `UnsupportedMath`，由调用方（P2）保留原文并标红，P1 不做标红。

**Tech Stack:** Python 3.10+、uv、hatchling、lxml、latex2mathml、python-docx（>=1.2）、PyYAML、pytest。OMML 元素名和属性以 ECMA-376 Part 1 §22.1 为准。

---

## 范围和硬约束

P1 只做这些：项目骨架；`src/thesis_format/math/latex_to_omml.py`；`tests/math/cases.yaml` 里的 34 个样例；`scripts/math_preview.py`；`docs/reports/p1-math-feasibility.md` 模板。P2 会假设骨架已经按下面的样子存在，所以文件名、包名、入口名一字不能改。

- 仓库根目录是克隆下来的目录，git 已初始化。下面所有命令都在这个目录里执行。
- 不能使用微软的 `MML2OMML.XSL`（设计文档 §6.3）。
- `.gitignore` 里已经有 `.DS_Store` 和参考资料目录的排除规则，只能追加，不能覆盖。
- 访问 PyPI 不通时，先 `export https_proxy=http://127.0.0.1:7897 http_proxy=http://127.0.0.1:7897`。
- 提交信息用英文、Conventional Commits 格式，结尾加 `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`（见路线图「共用的约定」）。下面的提交命令用两个 `-m` 来写这一行。
- 代码注释用英文。

## 计划里的代码已经验证过

计划作者在临时目录里按本计划的每一步原样执行过一遍，各步骤给出的测试输出都是实际输出。同时用 ECMA-376 第 5 版 Transitional 的 `shared-math.xsd` 对 29 个转换结果做过 schema 校验，全部通过（XSD 只在临时目录里用，不进仓库）。校验只证明元素的结构和顺序合法，不证明 WPS 里渲染得对，渲染要靠 Task 6 的人工检查。

## latex2mathml 的实际行为

下面这些是打印 `latex2mathml 3.81.1` 的实际输出后得出的，映射的设计依赖它们。执行时不用重新核对，但升级 `latex2mathml` 之后如果测试变红，先看这一节。

| 现象 | 映射怎么处理 |
|---|---|
| `convert()` 默认 `display="inline"`，此时 `\sum_{i=1}^n` 输出 `msubsup`；`display="block"` 才输出 `munderover` | `latex_to_omml(latex, display=True)` 默认传 `block`，求和上下限在符号正上方、正下方 |
| `\left( … \right)` 输出 `mrow`，里面第一个子节点是 `<mo fence="true" form="prefix">`，最后一个是 `form="postfix"`。不是 `mfenced`。`\left.` 的那一侧是空的 `mo` | 转成 `m:d`，空的一侧写 `endChr=""` |
| `pmatrix`、`bmatrix`、`vmatrix` 输出三个并列节点：`mo`、`mtable`、`mo`，没有 `fence` 属性 | 规则 `_rule_matrix_fence` 把三个节点合成一个 `m:d` 加 `m:m` |
| `cases` 输出 `mrow[mo 前缀 {, mtable]`，没有右括号，每个 `mtd` 带 `columnalign="left"` | 转成 `m:d`（`endChr=""`）加左对齐的 `m:m` |
| `aligned` 输出一个扁平的 `mrow`，`&` 变成 `<mi>&</mi>`（不是合法 XML），`\\` 变成 `mspace linebreak="newline"`；`split` 才输出 `mtable`（第一列右对齐，第二列左对齐）；`align` 会加上 `(1)` 编号列 | 预处理把 `aligned` 改写成 `split`，`mtable` 的第一列是 `right` 时转成 `m:eqArr` |
| 未知命令输出 `<mi>\foo</mi>`；未知环境（如 `tikzpicture`）只丢掉环境名，保留正文 | `<mi>` 或 `<mo>` 以反斜杠开头就抛 `UnsupportedMath`；预处理检查环境名白名单 |
| `\tag{1}` 变成文字 `(1)`，`\operatorname*` 输出乱码，都没有报错 | 预处理直接拒绝 |
| `\mathrm{d}` 这类单个字母丢掉正体信息（输出普通的 `<mi>d</mi>`）；`\mathrm{max}` 每个字母一个 `<mi mathvariant="normal">` | 预处理把单字母 `\mathrm{X}` 改写成 `\text{X}`；连续的同 `mathvariant` 的 `mi` 合并成一个正体 run |
| `\mathbf{x}` 输出 Unicode 数学粗体字母（U+1D431） | 换回普通字母，加 `m:sty val="b"` |
| `\sin` 等输出 `<mi>sin</mi>`；`\lim`、`\max`、`\min`、`\det` 输出 `<mo>`，而且 `\lim_{x\to0}` 用的是 `msub`，不是 `munder` | 函数名规则同时认这两种；`lim`、`max`、`min` 等带下标时转成 `m:limLow` |
| `\hat` 等重音符号输出 `mover`，第二个子节点是 `mo`；`\overline` 和 `\underline` 的 `mo` 是 U+2015 | 前者转 `m:acc`，后者转 `m:bar` |
| `\binom` 输出两个带 `minsize` 的括号加 `mfrac linethickness="0"` | 拒绝（P1 不做二项式系数） |
| `\max_a^b` 输出 `msubsup`，`\max\limits_a^b` 输出 `munderover`（三个子节点） | 前者转成 `m:sSubSup`；后者抛 `UnsupportedMath`，报错信息写明「函数名上方的上下限不支持」 |
| `\begin{aligned}[t]`、`\begin{array}[t]{cc}` 里的可选参数 `[t]` 会让 latex2mathml 抛 `InvalidAlignmentError`，不会留在正文里 | 预处理提前检查，抛 `UnsupportedMath`，节点名写成 `\begin{aligned}[` |
| `\sum_{i=1}^n -x_i` 里，负号在 MathML 中是求和后面的一个并列 `mo`，和二元减号写法一样 | `_body_end` 区分：操作数开头、或紧跟在另一个运算符后面的 `+`、`-` 是一元符号，留在操作数里 |
| `\begin{bmatrix}…\end{bmatrix}^{-1}` 输出的 `msup` 有 4 个子节点 | 子节点个数不对一律拒绝 |

## 文件结构

| 文件 | 职责 | 哪个任务创建 |
|---|---|---|
| `pyproject.toml`、`uv.lock` | 包名、依赖、命令行入口、构建后端 | Task 1 |
| `.gitignore` | 追加构建产物、虚拟环境、预览文件 | Task 1、Task 5 |
| `src/thesis_format/__init__.py` | 版本号 | Task 1 |
| `src/thesis_format/cli.py` | 命令行入口，现在只有 `--version` | Task 1 |
| `tests/test_smoke.py` | 骨架冒烟测试 | Task 1 |
| `src/thesis_format/math/__init__.py` | 空文件，让 `math` 成为子包 | Task 2 |
| `src/thesis_format/math/omml.py` | 构造 OMML 元素的小函数（命名空间、`el`、`run`、`mark_alignment`、`omath`） | Task 2 |
| `src/thesis_format/math/latex_to_omml.py` | `UnsupportedMath`、预处理、`_Converter`、`latex_to_omml()` | Task 2 起，Task 3、4 追加 |
| `tests/math/cases.yaml` | 34 个样例和结构断言 | Task 2 起，Task 3、4 追加 |
| `tests/math/test_latex_to_omml.py` | 读 `cases.yaml` 逐条测试，另有几条独立测试 | Task 2，Task 3 追加一条 |
| `scripts/math_preview.py` | 生成 `math_preview.docx` | Task 5 |
| `tests/math/test_math_preview.py` | 预览文件能被 python-docx 重新打开，公式数量对 | Task 5 |
| `docs/reports/p1-math-feasibility.md` | 验证报告 | Task 6 |

`cases.yaml` 的格式：每条有 `id`、`note`（人工看渲染时留意什么）、`latex`、`expect`。`expect: ok` 的写 `checks`，是一组 XPath 表达式，在 `m:oMath` 根上求值，结果必须为真（前缀 `m:` 指 OMML 命名空间）。`expect: unsupported` 的写 `node`，异常的 `node` 字段必须包含这段文字。

---

### Task 1: 项目骨架

**Files:**
- Create: `pyproject.toml`
- Create: `src/thesis_format/__init__.py`
- Create: `src/thesis_format/cli.py`
- Create: `tests/test_smoke.py`
- Modify: `.gitignore`（只追加）
- 自动生成：`uv.lock`、`.venv/`

- [ ] **Step 1: 确认工作区干净**

路线图和计划文件都已经提交进版本库。开始之前先确认工作区没有未提交的改动，免得后面的提交混进无关内容。

```bash
# 在仓库根目录执行
git status --short
```

Expected: 没有任何输出。有输出的话先停下来，问清楚这些改动是哪来的，再继续。

- [ ] **Step 2: 写失败的冒烟测试**

创建 `tests/test_smoke.py`：

```python
import pytest

import thesis_format
from thesis_format.cli import main


def test_version_string():
    assert thesis_format.__version__ == "0.1.0"


def test_cli_version_flag(capsys):
    with pytest.raises(SystemExit) as exc:
        main(["--version"])
    assert exc.value.code == 0
    assert "0.1.0" in capsys.readouterr().out


def test_cli_without_args_returns_zero():
    assert main([]) == 0
```

- [ ] **Step 3: 运行测试，确认失败**

Run: `uv run pytest`

Expected: 失败。现在还没有 `pyproject.toml`，uv 找不到 pytest，输出类似 ``error: Failed to spawn: `pytest` ``。

- [ ] **Step 4: 写 pyproject.toml、包和命令行入口**

创建 `pyproject.toml`（没有 `readme` 字段：README 是 P4 的内容，hatchling 找不到声明的 readme 文件会构建失败）：

```toml
[project]
name = "thesis-format"
version = "0.1.0"
description = "Format Chinese degree theses in Word (docx) from Markdown or messy drafts"
requires-python = ">=3.10"
license = { text = "MIT" }
dependencies = [
    "python-docx>=1.2",
    "lxml",
    "pydantic>=2",
    "pyyaml",
    "markdown-it-py",
    "mdit-py-plugins",
    "latex2mathml",
]

[project.scripts]
thesis-format = "thesis_format.cli:main"

[dependency-groups]
dev = ["pytest"]

[build-system]
requires = ["hatchling"]
build-backend = "hatchling.build"

[tool.hatch.build.targets.wheel]
packages = ["src/thesis_format"]

[tool.pytest.ini_options]
testpaths = ["tests"]
```

创建 `src/thesis_format/__init__.py`，内容只有一行：

```python
__version__ = "0.1.0"
```

创建 `src/thesis_format/cli.py`：

```python
"""Command line entry point for thesis-format."""

from __future__ import annotations

import argparse

from thesis_format import __version__


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="thesis-format",
        description="Format Chinese degree theses in Word (docx).",
    )
    parser.add_argument(
        "--version", action="version", version=f"%(prog)s {__version__}"
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    parser.parse_args(argv)
    return 0
```

- [ ] **Step 5: 追加 .gitignore 规则**

现有的 `.gitignore` 已经有 `.DS_Store` 和参考资料目录的规则，而且以换行结尾。用 `>>` 追加，不要用 `>`：

```bash
printf '%s\n' '.venv/' '__pycache__/' '*.egg-info/' 'dist/' '.pytest_cache/' >> .gitignore
cat .gitignore
```

Expected: 前三行还是原来的 `.DS_Store`、注释行、`北京印刷学院研究生学位论文撰写规范/`，后面多出刚才追加的五行。

- [ ] **Step 6: 建环境，运行测试，确认通过**

```bash
uv sync
uv run pytest -v
uv run thesis-format --version
```

Expected: `uv sync` 装好依赖，生成 `uv.lock` 和 `.venv/`。pytest 输出 `3 passed`。最后一条命令输出 `thesis-format 0.1.0`。

- [ ] **Step 7: 提交**

```bash
git add .gitignore pyproject.toml uv.lock src tests
git status --short
git commit -m "chore: scaffold thesis-format package" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

Expected: `git status --short` 列出 `.gitignore`（M）、`pyproject.toml`、`uv.lock`、`src/thesis_format/__init__.py`、`src/thesis_format/cli.py`、`tests/test_smoke.py`，不出现 `.venv`、`__pycache__`。

---

### Task 2: 转换器核心：叶子节点、分数、根号、上下标，加测试框架

这一任务建好测试框架和第一组 10 个样例（分数、根号、上下标、文本、粗体、正体、传递函数），外加 2 个预期不支持的样例。

**Files:**
- Create: `src/thesis_format/math/__init__.py`（空文件）
- Create: `src/thesis_format/math/omml.py`
- Create: `src/thesis_format/math/latex_to_omml.py`
- Create: `tests/math/cases.yaml`
- Create: `tests/math/test_latex_to_omml.py`

- [ ] **Step 1: 写 OMML 构造函数**

```bash
mkdir -p src/thesis_format/math tests/math
touch src/thesis_format/math/__init__.py
```

创建 `src/thesis_format/math/omml.py`。这个文件没有独立测试，由下面的转换器测试间接覆盖：

```python
"""Helpers that build OMML elements with lxml.

Element and attribute names follow ECMA-376 Part 1, section 22.1 (Office Math).
"""

from __future__ import annotations

from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NSMAP = {"m": M_NS, "w": W_NS}
MATH_FONT = "Cambria Math"


def qn(tag: str) -> str:
    """Return the Clark-notation name of an element in the OMML namespace."""
    return f"{{{M_NS}}}{tag}"


def el(tag: str, *children: etree._Element, val: str | int | None = None) -> etree._Element:
    """Build `<m:tag m:val=val>` with the given children."""
    node = etree.Element(qn(tag))
    if val is not None:
        node.set(qn("val"), str(val))
    for child in children:
        node.append(child)
    return node


def run(
    text: str,
    sty: str | None = None,
    nor: bool = False,
    aln: bool = False,
) -> etree._Element:
    """Build an `m:r` run.

    sty: `p` (upright), `b`, `i`, `bi`; None keeps Word's default (italic letters).
    nor: normal text (used for `\\text`); takes precedence over sty. Normal text
        carries no font of its own, so it follows the body font of the document.
        Every other run is set in Cambria Math.
    aln: alignment point of an equation array row.
    """
    r = el("r")
    if nor or sty or aln:
        pr = el("rPr")
        if nor:
            pr.append(el("nor"))
        elif sty:
            pr.append(el("sty", val=sty))
        if aln:
            pr.append(el("aln"))
        r.append(pr)
    if not nor:
        wpr = etree.SubElement(r, f"{{{W_NS}}}rPr")
        fonts = etree.SubElement(wpr, f"{{{W_NS}}}rFonts")
        fonts.set(f"{{{W_NS}}}ascii", MATH_FONT)
        fonts.set(f"{{{W_NS}}}hAnsi", MATH_FONT)
    t = etree.SubElement(r, qn("t"))
    t.text = text
    t.set(f"{{{XML_NS}}}space", "preserve")
    return r


def mark_alignment(children: list[etree._Element]) -> list[etree._Element]:
    """Mark the start of `children` as an alignment point (`m:aln`).

    If the first child is a plain run, the marker goes into its `m:rPr`.
    Otherwise an empty marker run is put in front.
    """
    if children and children[0].tag == qn("r"):
        first = children[0]
        pr = first.find(qn("rPr"))
        if pr is None:
            pr = el("rPr")
            first.insert(0, pr)
        pr.append(el("aln"))
        return children
    marker = run("", aln=True)
    return [marker, *children]


def omath(children: list[etree._Element]) -> etree._Element:
    """Wrap converted children into the root `m:oMath` element."""
    root = etree.Element(qn("oMath"), nsmap=NSMAP)
    for child in children:
        root.append(child)
    etree.cleanup_namespaces(root, top_nsmap=NSMAP)
    return root
```

- [ ] **Step 2: 写失败的测试**

创建 `tests/math/test_latex_to_omml.py`：

```python
"""Structure tests for LaTeX to OMML conversion, driven by cases.yaml."""

from pathlib import Path

import pytest
import yaml
from lxml import etree

from thesis_format.math.latex_to_omml import UnsupportedMath, latex_to_omml
from thesis_format.math.omml import M_NS, W_NS

CASES = yaml.safe_load((Path(__file__).parent / "cases.yaml").read_text(encoding="utf-8"))
NS = {"m": M_NS, "w": W_NS}
OK_CASES = [c for c in CASES if c["expect"] == "ok"]
UNSUPPORTED_CASES = [c for c in CASES if c["expect"] == "unsupported"]


def _dump(root):
    return etree.tostring(root, pretty_print=True, encoding="unicode")


@pytest.mark.parametrize("case", OK_CASES, ids=lambda c: c["id"])
def test_converts_and_matches_structure(case):
    root = latex_to_omml(case["latex"])
    assert root.tag == f"{{{M_NS}}}oMath"
    assert case["checks"], "a case without checks would pass without proving anything"
    for xpath in case["checks"]:
        assert root.xpath(xpath, namespaces=NS), f"check failed: {xpath}\n{_dump(root)}"


@pytest.mark.parametrize("case", UNSUPPORTED_CASES, ids=lambda c: c["id"])
def test_unsupported_raises_with_node_and_latex(case):
    with pytest.raises(UnsupportedMath) as info:
        latex_to_omml(case["latex"])
    assert case["node"] in info.value.node
    assert info.value.latex == case["latex"]


def test_case_ids_are_unique():
    ids = [c["id"] for c in CASES]
    assert len(ids) == len(set(ids))


def test_unknown_environment_is_refused():
    with pytest.raises(UnsupportedMath) as info:
        latex_to_omml(r"\begin{tikzpicture} a \end{tikzpicture}")
    assert "tikzpicture" in info.value.node


def test_bare_ampersand_is_refused():
    with pytest.raises(UnsupportedMath):
        latex_to_omml(r"a & b")


def test_math_runs_use_cambria_math_and_text_runs_follow_body_font():
    root = latex_to_omml(r"x\text{abc}")
    fonts = root.xpath("/m:oMath/m:r[not(m:rPr/m:nor)]/w:rPr/w:rFonts/@w:ascii", namespaces=NS)
    assert fonts == ["Cambria Math"]
    assert root.xpath("/m:oMath/m:r[m:rPr/m:nor]", namespaces=NS)
    assert not root.xpath("/m:oMath/m:r[m:rPr/m:nor]/w:rPr", namespaces=NS)
```

创建 `tests/math/cases.yaml`，先放第一组样例：

```yaml
# 样例公式。每条：id、note（人工看渲染时要留意什么）、latex、expect（ok 或 unsupported）。
# expect 为 ok 的写 checks：XPath 表达式，在 m:oMath 根上求值，结果必须为真。前缀 m: 是 OMML 命名空间，w: 是 WordprocessingML 命名空间。
# expect 为 unsupported 的写 node：异常的 node 字段里必须包含这段文字。

# ---- 第一组：分数、根号、上下标、文本、正斜体 ----
- id: frac_simple
  note: 最简分数
  latex: '\frac{a}{b}'
  expect: ok
  checks:
    - "string(/m:oMath/m:f/m:num)='a'"
    - "string(/m:oMath/m:f/m:den)='b'"

- id: frac_derivative
  note: 微分算子 d 要用正体，y 和 x 用斜体
  latex: '\frac{\mathrm{d}y}{\mathrm{d}x}'
  expect: ok
  checks:
    - "boolean(/m:oMath/m:f/m:num/m:r[m:rPr/m:nor][string(m:t)='d'])"
    - "string(/m:oMath/m:f/m:num)='dy'"
    - "string(/m:oMath/m:f/m:den)='dx'"

- id: subscript_double
  note: 双字符下标
  latex: 'a_{ij}'
  expect: ok
  checks:
    - "string(/m:oMath/m:sSub/m:e)='a'"
    - "string(/m:oMath/m:sSub/m:sub)='ij'"

- id: subsup_both
  note: 上下标同时出现，必须是 sSubSup，不能拆成两层
  latex: 'x_i^2'
  expect: ok
  checks:
    - "boolean(/m:oMath/m:sSubSup[string(m:e)='x' and string(m:sub)='i' and string(m:sup)='2'])"

- id: sqrt_sum_squares
  note: 平方根，不显示根指数
  latex: '\sqrt{x^2+y^2}'
  expect: ok
  checks:
    - "boolean(/m:oMath/m:rad/m:radPr/m:degHide[@m:val='1'])"
    - "boolean(/m:oMath/m:rad/m:e/m:sSup)"
    - "string(/m:oMath/m:rad/m:e)='x2+y2'"

- id: root_cube
  note: 三次方根，根指数 3 要显示
  latex: '\sqrt[3]{x}'
  expect: ok
  checks:
    - "string(/m:oMath/m:rad/m:deg)='3'"
    - "string(/m:oMath/m:rad/m:e)='x'"
    - "not(/m:oMath/m:rad/m:radPr/m:degHide)"

- id: text_unit
  note: 单位用 \text，正体
  latex: 'v = 5\ \text{m/s}'
  expect: ok
  checks:
    - "boolean(/m:oMath/m:r[m:rPr/m:nor][string(m:t)='m/s'])"
    - "not(/m:oMath/m:r[m:rPr/m:nor]/w:rPr)"

- id: bold_symbols
  note: 粗体矩阵、向量符号，三个字母都应是粗体
  latex: '\mathbf{A}\mathbf{x}=\mathbf{b}'
  expect: ok
  checks:
    - "count(/m:oMath/m:r[m:rPr/m:sty/@m:val='b'])=3"
    - "boolean(/m:oMath/m:r[m:rPr/m:sty/@m:val='b'][string(m:t)='A'])"

- id: mathrm_upright_subscript
  note: 下标里的 max 是正体，不是三个斜体字母
  latex: 'y_{\mathrm{max}}'
  expect: ok
  checks:
    - "boolean(/m:oMath/m:sSub/m:sub/m:r[m:rPr/m:sty/@m:val='p'][string(m:t)='max'])"

- id: transfer_function
  note: 二阶系统传递函数，分子分母里都有上下标
  latex: 'G(s)=\frac{\omega_n^2}{s^2+2\zeta\omega_n s+\omega_n^2}'
  expect: ok
  checks:
    - "boolean(/m:oMath/m:f/m:num/m:sSubSup[string(m:e)='ω' and string(m:sub)='n' and string(m:sup)='2'])"
    - "count(/m:oMath/m:f/m:den/m:sSup)=1"
    - "string(/m:oMath/m:f/m:den)='s2+2ζωns+ωn2'"

- id: unsupported_unknown_command
  note: 未知命令必须报不支持，不能静默变成文字
  latex: '\foo x'
  expect: unsupported
  node: foo

- id: unsupported_binom
  note: 二项式系数转不了，要报不支持，不能画成没有分数线的普通分数
  latex: '\binom{n}{k}'
  expect: unsupported
  node: mfrac
```

- [ ] **Step 3: 运行测试，确认失败**

Run: `uv run pytest tests/math -q`

Expected: 收集阶段报错，`ModuleNotFoundError: No module named 'thesis_format.math.latex_to_omml'`，输出末尾是 `1 error`。

- [ ] **Step 4: 写转换器核心**

创建 `src/thesis_format/math/latex_to_omml.py`：

```python
"""Convert LaTeX math into OMML (the formula format used by Word and WPS).

Two steps: `latex2mathml` turns LaTeX into MathML, then the mapping in this
module turns MathML into an `m:oMath` element. Microsoft's MML2OMML.XSL is not
used. Anything the mapping cannot translate faithfully raises `UnsupportedMath`,
so that the caller can keep the LaTeX source instead of emitting a formula
whose meaning changed.
"""

from __future__ import annotations

import re
import unicodedata

import latex2mathml.converter
from lxml import etree

from thesis_format.math.omml import el, mark_alignment, omath, run


class UnsupportedMath(Exception):
    """A formula uses a construct the converter cannot map safely."""

    def __init__(self, node: str, latex: str, detail: str = "") -> None:
        self.node = node
        self.latex = latex
        self.detail = detail
        message = f"unsupported math node {node!r} in {latex!r}"
        if detail:
            message += f" ({detail})"
        super().__init__(message)


# Environments the mapping knows. latex2mathml silently drops the name of an
# unknown environment and keeps its body, which would change the meaning.
_ENVIRONMENTS = {
    "matrix", "pmatrix", "bmatrix", "Bmatrix", "vmatrix", "Vmatrix",
    "cases", "aligned", "split", "array",
}
_ENV_RE = re.compile(r"\\begin\{([A-Za-z*]+)\}")
# \begin{aligned}[t]: latex2mathml cannot parse the optional alignment argument.
_ENV_OPTION = re.compile(r"\\begin\{(aligned|array)\}\[")
# latex2mathml turns these into plain text or garbage without any error.
_UNSUPPORTED_SOURCE = re.compile(r"\\tag\b|\\operatorname\*")
# latex2mathml loses the upright style of a single-letter \mathrm{d}.
_SINGLE_MATHRM = re.compile(r"\\mathrm\{\s*([A-Za-z])\s*\}")

# <mi mathvariant=...> to m:sty. Anything else (script, fraktur, ...) is refused.
_VARIANT_STY = {"normal": "p", "bold": "b", "italic": "i", "bold-italic": "bi"}

# <mspace width=...> to a Unicode space character.
_SPACES = {
    "0.167em": "\u2009",
    "0.222em": "\u2005",
    "0.278em": "\u2004",
    "0.333em": "\u2004",
    "1em": "\u2003",
    "2em": "\u2003\u2003",
}


def _preprocess(latex: str) -> str:
    """Reject or rewrite LaTeX that latex2mathml would mishandle."""
    match = _UNSUPPORTED_SOURCE.search(latex)
    if match:
        raise UnsupportedMath(match.group(0), latex, "not supported")
    option = _ENV_OPTION.search(latex)
    if option:
        raise UnsupportedMath(
            f"\\begin{{{option.group(1)}}}[", latex, "optional alignment argument"
        )
    for name in _ENV_RE.findall(latex):
        if name not in _ENVIRONMENTS:
            raise UnsupportedMath(f"\\begin{{{name}}}", latex, "unknown environment")
    # `aligned` comes out of latex2mathml as a flat row with a bare `&`, which is
    # not even valid XML. `split` produces a proper table with the same layout.
    latex = latex.replace(r"\begin{aligned}", r"\begin{split}")
    latex = latex.replace(r"\end{aligned}", r"\end{split}")
    return _SINGLE_MATHRM.sub(r"\\text{\1}", latex)


def _local(node: etree._Element) -> str:
    return etree.QName(node).localname


def _text(node: etree._Element) -> str:
    return node.text or ""


def _mi_style(text: str, variant: str | None) -> tuple[str, str | None]:
    """Return the text and `m:sty` value for an `<mi>`; None means default italic."""
    sty = _VARIANT_STY.get(variant) if variant else None
    if len(text) == 1:
        # \mathbf{x} arrives as a Unicode bold letter. Use the plain letter plus sty.
        name = unicodedata.name(text, "")
        if name.startswith("MATHEMATICAL BOLD ITALIC "):
            return unicodedata.normalize("NFKC", text), "bi"
        if name.startswith("MATHEMATICAL BOLD "):
            return unicodedata.normalize("NFKC", text), "b"
        if name.startswith("MATHEMATICAL ITALIC "):
            return unicodedata.normalize("NFKC", text), "i"
    if sty is None and (len(text) > 1 or not text.isalpha()):
        sty = "p"
    return text, sty


class _Converter:
    """Walks a MathML tree and builds OMML elements."""

    def __init__(self, latex: str) -> None:
        self.latex = latex
        # Rules look at a position in a sibling list and may consume several
        # siblings at once. Each returns (elements, next_index) or None.
        self._rules = [self._rule_merge_runs]

    def fail(self, node: str, detail: str = "") -> None:
        raise UnsupportedMath(node, self.latex, detail)

    # -- sibling sequences ------------------------------------------------

    def seq(self, nodes: list[etree._Element]) -> list[etree._Element]:
        out: list[etree._Element] = []
        i = 0
        while i < len(nodes):
            for rule in self._rules:
                result = rule(nodes, i)
                if result is not None:
                    elements, i = result
                    out.extend(elements)
                    break
            else:
                out.extend(self.node(nodes[i]))
                i += 1
        return out

    def node(self, node: etree._Element) -> list[etree._Element]:
        tag = _local(node)
        handler = getattr(self, f"_t_{tag}", None)
        if handler is None:
            self.fail(tag)
        return handler(node)

    def container(self, tag: str, nodes: list[etree._Element]) -> etree._Element:
        return el(tag, *self.seq(nodes))

    def need(self, node: etree._Element, count: int) -> list[etree._Element]:
        kids = list(node)
        if len(kids) != count:
            self.fail(f"{_local(node)}[{len(kids)} children]", f"expected {count}")
        return kids

    def _rule_merge_runs(self, nodes, i):
        """Merge neighbouring `<mi>` that share a mathvariant (\\mathrm{max})."""
        first = nodes[i]
        variant = first.get("mathvariant")
        if _local(first) != "mi" or variant is None:
            return None
        j = i
        while (
            j < len(nodes)
            and _local(nodes[j]) == "mi"
            and nodes[j].get("mathvariant") == variant
        ):
            j += 1
        if j == i + 1:
            return None
        if variant not in _VARIANT_STY:
            self.fail(f"mi[mathvariant={variant}]")
        text, sty = _mi_style("".join(_text(n) for n in nodes[i:j]), variant)
        return [run(text, sty)], j

    # -- leaves -----------------------------------------------------------

    def _t_mi(self, node):
        text = _text(node)
        if text.startswith("\\"):
            self.fail(f"mi({text})", "unknown LaTeX command")
        if not text:
            return []
        variant = node.get("mathvariant")
        if variant is not None and variant not in _VARIANT_STY:
            self.fail(f"mi[mathvariant={variant}]")
        text, sty = _mi_style(text, variant)
        return [run(text, sty)]

    def _t_mn(self, node):
        return [run(_text(node))] if _text(node) else []

    def _t_mo(self, node):
        text = _text(node)
        if text.startswith("\\"):
            self.fail(f"mo({text})", "unknown LaTeX command")
        if not text:
            return []
        return [run(text, "p" if text.isalpha() else None)]

    def _t_mtext(self, node):
        return [run(_text(node), nor=True)] if _text(node) else []

    def _t_mspace(self, node):
        width = node.get("width", "")
        if node.get("linebreak"):
            self.fail("mspace[linebreak]", "line breaks need an aligned environment")
        if width.startswith("negative"):
            return []
        if width in _SPACES:
            return [run(_SPACES[width], nor=True)]
        self.fail(f"mspace[width={width}]")

    # -- grouping ---------------------------------------------------------

    def _t_mrow(self, node):
        return self.seq(list(node))

    def _t_mstyle(self, node):
        if set(node.attrib) - {"displaystyle", "scriptlevel"} or node.get(
            "scriptlevel", "0"
        ) != "0":
            self.fail("mstyle", "only displaystyle is supported")
        return self.seq(list(node))

    # -- fractions, roots, scripts ---------------------------------------

    def _t_mfrac(self, node):
        if node.get("linethickness") == "0":
            self.fail("mfrac[linethickness=0]", "binomial coefficients are not supported")
        num, den = self.need(node, 2)
        return [el("f", self.container("num", [num]), self.container("den", [den]))]

    def _t_msqrt(self, node):
        return [
            el(
                "rad",
                el("radPr", el("degHide", val=1)),
                el("deg"),
                self.container("e", list(node)),
            )
        ]

    def _t_mroot(self, node):
        base, degree = self.need(node, 2)
        return [
            el("rad", el("radPr"), self.container("deg", [degree]), self.container("e", [base]))
        ]

    def _t_msub(self, node):
        base, sub = self.need(node, 2)
        return [el("sSub", self.container("e", [base]), self.container("sub", [sub]))]

    def _t_msup(self, node):
        base, sup = self.need(node, 2)
        return [el("sSup", self.container("e", [base]), self.container("sup", [sup]))]

    def _t_msubsup(self, node):
        base, sub, sup = self.need(node, 3)
        return [
            el(
                "sSubSup",
                self.container("e", [base]),
                self.container("sub", [sub]),
                self.container("sup", [sup]),
            )
        ]


def latex_to_omml(latex: str, display: bool = True) -> etree._Element:
    """Convert one LaTeX formula (no `$` delimiters) into an `m:oMath` element.

    display=True converts in display style: limits of sums and products go above
    and below the symbol. display=False converts in inline style, where they go
    to the side.

    Raises UnsupportedMath when the formula cannot be converted faithfully.
    """
    prepared = _preprocess(latex)
    try:
        mathml = latex2mathml.converter.convert(
            prepared, display="block" if display else "inline"
        )
    except Exception as exc:  # latex2mathml raises many unrelated exception types
        raise UnsupportedMath("latex2mathml", latex, f"{type(exc).__name__}: {exc}") from exc
    try:
        root = etree.fromstring(mathml.encode("utf-8"))
    except etree.XMLSyntaxError as exc:
        raise UnsupportedMath("mathml", latex, "latex2mathml produced invalid XML") from exc
    return omath(_Converter(latex).seq(list(root)))
```

- [ ] **Step 5: 运行测试，确认通过**

Run: `uv run pytest -q`

Expected: `19 passed`（冒烟测试 3 条，样例 12 条，另有 4 条独立测试）。

- [ ] **Step 6: 提交**

```bash
git add src tests
git commit -m "feat(math): convert fractions, radicals, scripts and text to OMML" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 3: 大算符、函数名、重音符号

这一任务加第二组 16 个样例（14 个预期成功，2 个预期不支持）：求和（含求和后面的一元负号和二元减号）、积分、连乘、极限、三角函数、重音符号、上划线，以及 `\max\limits_a^b` 这种转不了的写法。

**Files:**
- Modify: `src/thesis_format/math/latex_to_omml.py`
- Modify: `tests/math/cases.yaml`（追加）
- Modify: `tests/math/test_latex_to_omml.py`（追加一条测试）

- [ ] **Step 1: 写失败的测试**

把下面这段追加到 `tests/math/cases.yaml` 的末尾：

```yaml

# ---- 第二组：求和与积分（n-ary）、函数名、重音符号 ----
- id: sum_squares
  note: 求和，上下限在符号正上方、正下方
  latex: '\sum_{i=1}^{n} x_i^2'
  expect: ok
  checks:
    - "/m:oMath/m:nary/m:naryPr/m:chr/@m:val='∑'"
    - "/m:oMath/m:nary/m:naryPr/m:limLoc/@m:val='undOvr'"
    - "string(/m:oMath/m:nary/m:sub)='i=1'"
    - "string(/m:oMath/m:nary/m:sup)='n'"
    - "boolean(/m:oMath/m:nary/m:e/m:sSubSup)"

- id: sum_unary_minus
  note: 求和后面的负号是操作数的一部分，负号和 x_i 都在求和里面
  latex: '\sum_{i=1}^{n} -x_i'
  expect: ok
  checks:
    - "string(/m:oMath/m:nary/m:e)='−xi'"
    - "string(/m:oMath/m:nary/m:e/m:r[1])='−'"
    - "boolean(/m:oMath/m:nary/m:e/m:sSub[string(m:e)='x' and string(m:sub)='i'])"
    - "count(/m:oMath/m:r)=0"

- id: sum_binary_minus
  note: x_i 后面的减号是二元运算，减号和 y 在求和外面
  latex: '\sum_{i=1}^{n} x_i-y'
  expect: ok
  checks:
    - "string(/m:oMath/m:nary/m:e)='xi'"
    - "count(/m:oMath/m:nary/m:e/m:r)=0"
    - "count(/m:oMath/m:r)=2"
    - "string(/m:oMath/m:r[1])='−'"
    - "string(/m:oMath/m:r[2])='y'"

- id: integral_rms
  note: 积分上下限在符号右侧，dt 的 d 用正体
  latex: 'I = \sqrt{\frac{1}{T}\int_0^T i^2(t)\,\mathrm{d}t}'
  expect: ok
  checks:
    - "/m:oMath/m:rad/m:e/m:nary/m:naryPr/m:chr/@m:val='∫'"
    - "/m:oMath/m:rad/m:e/m:nary/m:naryPr/m:limLoc/@m:val='subSup'"
    - "string(/m:oMath/m:rad/m:e/m:nary/m:sub)='0'"
    - "string(/m:oMath/m:rad/m:e/m:nary/m:sup)='T'"
    - "contains(string(/m:oMath/m:rad/m:e/m:nary/m:e),'i2(t)')"
    - "boolean(/m:oMath/m:rad/m:e/m:nary/m:e/m:r[m:rPr/m:nor][string(m:t)='d'])"

- id: integral_fourier
  note: 无穷限积分，下限是负无穷
  latex: 'F(\omega)=\int_{-\infty}^{\infty} f(t)e^{-j\omega t}\,\mathrm{d}t'
  expect: ok
  checks:
    - "/m:oMath/m:nary/m:naryPr/m:chr/@m:val='∫'"
    - "string(/m:oMath/m:nary/m:sub)='−∞'"
    - "string(/m:oMath/m:nary/m:sup)='∞'"
    - "boolean(/m:oMath/m:nary/m:e/m:sSup)"
    - "boolean(/m:oMath/m:r[string(m:t)='='])"

- id: product_gain
  note: 连乘
  latex: '\prod_{k=1}^{N} G_k(s)'
  expect: ok
  checks:
    - "/m:oMath/m:nary/m:naryPr/m:chr/@m:val='∏'"
    - "string(/m:oMath/m:nary/m:sub)='k=1'"
    - "string(/m:oMath/m:nary/m:sup)='N'"
    - "string(/m:oMath/m:nary/m:e)='Gk(s)'"

- id: limit_sinc
  note: 极限，x→0 在 lim 正下方；分子里的 sin 是函数名
  latex: '\lim_{x\to 0}\frac{\sin x}{x}=1'
  expect: ok
  checks:
    - "boolean(/m:oMath/m:func/m:fName/m:limLow[string(m:e)='lim'][string(m:lim)='x→0'])"
    - "boolean(/m:oMath/m:func/m:e/m:f/m:num/m:func/m:fName[string(.)='sin'])"
    - "string(/m:oMath/m:func/m:e/m:f/m:num/m:func/m:e)='x'"
    - "string(/m:oMath/m:r[1])='='"

- id: function_trig
  note: sin、cos 是正体函数名，参数 θ 是斜体
  latex: '\sin\theta+\cos\theta'
  expect: ok
  checks:
    - "count(/m:oMath/m:func)=2"
    - "string(/m:oMath/m:func[1]/m:fName)='sin'"
    - "string(/m:oMath/m:func[2]/m:fName)='cos'"
    - "string(/m:oMath/m:func[1]/m:e)='θ'"
    - "string(/m:oMath/m:func[2]/m:e)='θ'"
    - "boolean(/m:oMath/m:func[1]/m:fName/m:r/m:rPr/m:sty[@m:val='p'])"

- id: function_power
  note: 函数名带指数，指数在 sin 上，不在 θ 上
  latex: '\sin^2\theta+\cos^2\theta=1'
  expect: ok
  checks:
    - "count(/m:oMath/m:func)=2"
    - "boolean(/m:oMath/m:func[1]/m:fName/m:sSup[string(m:e)='sin' and string(m:sup)='2'])"
    - "string(/m:oMath/m:func[1]/m:e)='θ'"
    - "string(/m:oMath/m:r[last()])='1'"

- id: function_max_subscript
  note: 下标里的 max 是正体文字，后面的 max 带下方条件
  latex: 'y_{\max}=\max_{t} y(t)'
  expect: ok
  checks:
    - "boolean(/m:oMath/m:sSub/m:sub/m:r[m:rPr/m:sty/@m:val='p'][string(m:t)='max'])"
    - "not(/m:oMath/m:sSub/m:sub/m:func)"
    - "boolean(/m:oMath/m:func/m:fName/m:limLow[string(m:e)='max' and string(m:lim)='t'])"
    - "string(/m:oMath/m:func/m:e)='y'"

- id: accent_hat
  note: 估计值符号 θ 带帽子
  latex: '\hat{\theta}'
  expect: ok
  checks:
    - "/m:oMath/m:acc/m:accPr/m:chr/@m:val='\u0302'"
    - "string(/m:oMath/m:acc/m:e)='θ'"

- id: accent_dots
  note: 动力学方程，一个点、两个点分别是一阶、二阶导数
  latex: 'M\ddot{q}+C\dot{q}+Kq=F'
  expect: ok
  checks:
    - "boolean(/m:oMath/m:acc[m:accPr/m:chr/@m:val='\u0308'][string(m:e)='q'])"
    - "boolean(/m:oMath/m:acc[m:accPr/m:chr/@m:val='\u0307'][string(m:e)='q'])"
    - "count(/m:oMath/m:acc)=2"

- id: accent_vector
  note: 向量箭头
  latex: '\vec{F}=m\vec{a}'
  expect: ok
  checks:
    - "count(/m:oMath/m:acc[m:accPr/m:chr/@m:val='\u20D7'])=2"
    - "boolean(/m:oMath/m:acc[string(m:e)='F'])"

- id: overline_underline
  note: 上划线和下划线是 m:bar，不是重音符号
  latex: '\overline{AB}+\underline{x}'
  expect: ok
  checks:
    - "boolean(/m:oMath/m:bar[m:barPr/m:pos/@m:val='top'][string(m:e)='AB'])"
    - "boolean(/m:oMath/m:bar[m:barPr/m:pos/@m:val='bot'][string(m:e)='x'])"

- id: unsupported_function_limits_above
  note: \limits 写法的 max 上下都有限，转不了，要报不支持，并且报错信息要看得懂
  latex: '\max\limits_{a}^{b} f(x)'
  expect: unsupported
  node: munderover(max)

- id: unsupported_overbrace
  note: 上大括号转不了，要报不支持
  latex: '\overbrace{a+b}^{c}'
  expect: unsupported
  node: mover
```

把下面这段追加到 `tests/math/test_latex_to_omml.py` 的末尾（两条测试：`display=False` 时求和上下限在符号右侧，`lim` 的下标仍然在正下方）：

```python


def test_inline_style_puts_limits_at_the_side():
    root = latex_to_omml(r"\sum_{i=1}^{n} x_i", display=False)
    limits = root.xpath("/m:oMath/m:nary/m:naryPr/m:limLoc/@m:val", namespaces=NS)
    assert limits == ["subSup"]


def test_inline_style_keeps_limit_function_below_the_name():
    root = latex_to_omml(r"\lim_{x\to 0} f", display=False)
    check = "boolean(/m:oMath/m:func/m:fName/m:limLow[string(m:e)='lim' and string(m:lim)='x→0'])"
    assert root.xpath(check, namespaces=NS)
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest -q`

Expected: `17 failed, 20 passed`。失败的是第二组 14 个预期成功的样例、`unsupported_function_limits_above`（现在报的节点名还不是 `munderover(max)`），以及新加的两条 `inline` 测试。`unsupported_overbrace` 此时已经通过（节点本来就不认识，抛的异常正好符合预期），这是正常的。

- [ ] **Step 3: 在 `latex_to_omml.py` 里改规则列表**

在 `_Converter.__init__` 里，把

```python
        self._rules = [self._rule_merge_runs]
```

改成

```python
        self._rules = [self._rule_nary, self._rule_function, self._rule_merge_runs]
```

规则的顺序有意义：先认大算符，再认函数名，最后合并正体字母。

- [ ] **Step 4: 追加大算符、函数名、重音的方法**

把下面整段代码插入到 `class _Converter` 的最后一个方法 `_t_msubsup` 之后、模块级函数 `def latex_to_omml(` 之前。保持 4 格缩进，前后各留一个空行。这段仍然属于 `_Converter` 类：

```python
    # -- big operators, function names, accents ----------------------------

    _SCRIPTS = ("msub", "msup", "msubsup", "munder", "mover", "munderover")
    # \sum \prod \coprod \int \iint \iiint \oint \oiint \oiiint \bigcup \bigcap \bigvee \bigwedge
    _NARY = {
        "∑", "∏", "∐", "∫", "∬", "∭",
        "∮", "∯", "∰", "⋃", "⋂", "⋁", "⋀",
    }
    _INTEGRALS = {"∫", "∬", "∭", "∮", "∯", "∰"}
    _OPENERS = {"(", "[", "{", "⟨"}
    _CLOSERS = {")", "]", "}", "⟩"}
    # An operand ends at these (outside brackets): + - = <= >= < > ~= +- -> , ;
    _BREAKS = {
        "+", "-", "−", "=", "≠", "≤", "≥", "<", ">", "≈",
        "≡", "±", "∓", "→", "⇒", "⇔", "∈", ",", ";",
    }
    _FUNCTIONS = {
        "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
        "sinh", "cosh", "tanh", "coth", "exp", "ln", "log", "lg", "det", "dim",
        "ker", "deg", "gcd", "arg", "Pr", "hom",
    }
    # Functions whose subscript sits under the name (m:limLow).
    _LIMIT_FUNCTIONS = {"lim", "limsup", "liminf", "max", "min", "sup", "inf"}
    # Accent characters from latex2mathml, and the combining characters Word uses
    # in `m:chr` (UnicodeMath, Unicode TR25).
    _ACCENTS = {
        "^": "\u0302", "ˇ": "\u030c", "˘": "\u0306", "´": "\u0301",
        "`": "\u0300", "~": "\u0303", "¯": "\u0305", "˙": "\u0307",
        "¨": "\u0308", "→": "\u20d7",
    }
    # latex2mathml uses U+2015 as the bar of both \overline and \underline.
    _BAR = "\u2015"

    def _paren_delta(self, node):
        """+1 for an opening bracket, -1 for a closing one, else 0."""
        if _local(node) in self._SCRIPTS and len(node):
            node = node[0]  # a closing bracket that carries a script: (x)^2
        if _local(node) == "mo" and node.get("fence") != "true":
            if _text(node) in self._OPENERS:
                return 1
            if _text(node) in self._CLOSERS:
                return -1
        return 0

    def _is_unary_sign(self, nodes, j, start):
        """A + or - at the start of an operand, or right after an operator."""
        if _local(nodes[j]) != "mo" or _text(nodes[j]) not in {"+", "-", "\u2212"}:
            return False
        if j == start:
            return True
        before = nodes[j - 1]
        return _local(before) == "mo" and self._paren_delta(before) >= 0

    def _body_end(self, nodes, start):
        """Index after the operand of a big operator."""
        depth = 0
        j = start
        while j < len(nodes):
            delta = self._paren_delta(nodes[j])
            is_break = _local(nodes[j]) == "mo" and _text(nodes[j]) in self._BREAKS
            if is_break and self._is_unary_sign(nodes, j, start):
                is_break = False
            if depth == 0 and (delta < 0 or is_break):
                break
            depth += delta
            j += 1
        return j

    def _nary_parts(self, node):
        """Return (char, script_tag, sub, sup) if node is a big operator, else None."""
        tag = _local(node)
        if tag == "mo" and _text(node) in self._NARY:
            return _text(node), None, None, None
        if tag in self._SCRIPTS and len(node):
            base = node[0]
            if _local(base) == "mo" and _text(base) in self._NARY:
                kids = self.need(node, 3 if tag in ("msubsup", "munderover") else 2)
                if tag in ("msub", "munder"):
                    return _text(base), tag, kids[1], None
                if tag in ("msup", "mover"):
                    return _text(base), tag, None, kids[1]
                return _text(base), tag, kids[1], kids[2]
        return None

    def _rule_nary(self, nodes, i):
        parts = self._nary_parts(nodes[i])
        if parts is None:
            return None
        char, tag, sub, sup = parts
        end = self._body_end(nodes, i + 1)
        stacked = tag in ("munder", "mover", "munderover") or (
            tag is None and char not in self._INTEGRALS
        )
        props = [el("chr", val=char), el("limLoc", val="undOvr" if stacked else "subSup")]
        if sub is None:
            props.append(el("subHide", val=1))
        if sup is None:
            props.append(el("supHide", val=1))
        nary = el(
            "nary",
            el("naryPr", *props),
            self.container("sub", [] if sub is None else [sub]),
            self.container("sup", [] if sup is None else [sup]),
            self.container("e", nodes[i + 1 : end]),
        )
        return [nary], end

    def _func_base(self, node):
        """Return (base_node, name) if node is a function name, possibly with scripts."""
        base = node[0] if _local(node) in self._SCRIPTS and len(node) else node
        text = _text(base)
        if _local(base) == "mi" and text in self._FUNCTIONS:
            return base, text
        if _local(base) == "mo" and len(text) > 1 and text.isalpha():
            return base, text  # \lim \max \min \det \operatorname{...}
        return None

    def _func_name(self, node, base, name):
        """Elements for the function name itself, scripts included."""
        name_run = run(name, "p")
        if node is base:
            return [name_run]
        tag = _local(node)
        if tag in ("munderover", "mover"):  # \max\limits_a^b, \lim\limits^a
            self.fail(f"{tag}({name})", "limits above a function name are not supported")
        kids = self.need(node, 3 if tag == "msubsup" else 2)
        if tag in ("msub", "munder") and name in self._LIMIT_FUNCTIONS:
            return [el("limLow", el("e", name_run), self.container("lim", [kids[1]]))]
        if tag == "msub":
            return [el("sSub", el("e", name_run), self.container("sub", [kids[1]]))]
        if tag == "msup":
            return [el("sSup", el("e", name_run), self.container("sup", [kids[1]]))]
        if tag == "msubsup":
            return [
                el(
                    "sSubSup",
                    el("e", name_run),
                    self.container("sub", [kids[1]]),
                    self.container("sup", [kids[2]]),
                )
            ]
        self.fail(f"{tag}({name})", "limits below this function name are not supported")

    def _func_arg(self, nodes, start):
        """The argument of a function: one atom, or a whole bracketed group."""
        if start >= len(nodes):
            return [], start
        first = nodes[start]
        if _local(first) == "mspace" or self._func_base(first) is not None:
            return [], start
        if _local(first) == "mo":
            if self._paren_delta(first) <= 0:
                return [], start  # an operator follows: the function has no argument
            depth = 0
            for j in range(start, len(nodes)):
                depth += self._paren_delta(nodes[j])
                if depth == 0:
                    return nodes[start : j + 1], j + 1
            return nodes[start:], len(nodes)
        return [first], start + 1

    def _rule_function(self, nodes, i):
        found = self._func_base(nodes[i])
        if found is None:
            return None
        name = self._func_name(nodes[i], *found)
        arg, end = self._func_arg(nodes, i + 1)
        if not arg:
            return name, i + 1  # no argument (e.g. y_{\max}): keep the name as text
        func = el("func", el("fName", *name), self.container("e", arg))
        return [func], end

    def _bar(self, position, base):
        return el("bar", el("barPr", el("pos", val=position)), self.container("e", [base]))

    def _t_mover(self, node):
        base, mark = self.need(node, 2)
        char = _text(mark) if _local(mark) == "mo" else ""
        if char in self._ACCENTS:
            chr_el = el("chr", val=self._ACCENTS[char])
            return [el("acc", el("accPr", chr_el), self.container("e", [base]))]
        if char == self._BAR:
            return [self._bar("top", base)]
        self.fail(f"mover({char})", "only accents and \\overline are supported")

    def _t_munder(self, node):
        base, mark = self.need(node, 2)
        if _local(mark) == "mo" and _text(mark) == self._BAR:
            return [self._bar("bot", base)]
        self.fail("munder", "only \\underline is supported")
```

- [ ] **Step 5: 运行测试，确认通过**

Run: `uv run pytest -q`

Expected: `37 passed`。

- [ ] **Step 6: 提交**

```bash
git add src tests
git commit -m "feat(math): convert big operators, function names and accents" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 4: 括号、矩阵、cases、aligned

这一任务加第三组 6 个样例：自动伸缩的括号、矩阵、分段函数、等号对齐的方程组、带大括号的联立方程组，外加 1 个预期不支持的（`aligned` 带 `[t]` 参数）。做完 34 个样例齐了（29 个预期成功，5 个预期不支持）。

**Files:**
- Modify: `src/thesis_format/math/latex_to_omml.py`
- Modify: `tests/math/cases.yaml`（追加）

- [ ] **Step 1: 写失败的测试**

把下面这段追加到 `tests/math/cases.yaml` 的末尾：

```yaml

# ---- 第三组：括号、矩阵、cases、aligned ----
- id: delimiter_abs_power
  note: 自动伸缩的竖线括号，整体带平方
  latex: '\left|\frac{a}{b}\right|^2'
  expect: ok
  checks:
    - "/m:oMath/m:sSup/m:e/m:d/m:dPr/m:begChr/@m:val='|'"
    - "/m:oMath/m:sSup/m:e/m:d/m:dPr/m:endChr/@m:val='|'"
    - "boolean(/m:oMath/m:sSup/m:e/m:d/m:e/m:f)"
    - "string(/m:oMath/m:sSup/m:sup)='2'"

- id: matrix_rotation
  note: 2×2 旋转矩阵，方括号，单元格里有函数名和负号
  latex: '\begin{bmatrix}\cos\theta & -\sin\theta \\ \sin\theta & \cos\theta\end{bmatrix}'
  expect: ok
  checks:
    - "/m:oMath/m:d/m:dPr/m:begChr/@m:val='['"
    - "/m:oMath/m:d/m:dPr/m:endChr/@m:val=']'"
    - "count(/m:oMath/m:d/m:e/m:m/m:mr)=2"
    - "count(/m:oMath/m:d/m:e/m:m/m:mr[1]/m:e)=2"
    - "count(/m:oMath/m:d/m:e/m:m/m:mPr/m:mcs/m:mc)=2"
    - "/m:oMath/m:d/m:e/m:m/m:mPr/m:mcs/m:mc[1]/m:mcPr/m:mcJc/@m:val='center'"
    - "string(/m:oMath/m:d/m:e/m:m/m:mr[1]/m:e[2])='−sinθ'"
    - "boolean(/m:oMath/m:d/m:e/m:m/m:mr[2]/m:e[1]/m:func)"

- id: cases_piecewise
  note: 分段函数，左大括号，没有右括号，两列都左对齐
  latex: 'f(x)=\begin{cases} 1, & x>0 \\ 0, & x\le 0 \end{cases}'
  expect: ok
  checks:
    - "/m:oMath/m:d/m:dPr/m:begChr/@m:val='{'"
    - "/m:oMath/m:d/m:dPr/m:endChr/@m:val=''"
    - "count(/m:oMath/m:d/m:e/m:m/m:mr)=2"
    - "/m:oMath/m:d/m:e/m:m/m:mPr/m:mcs/m:mc[2]/m:mcPr/m:mcJc/@m:val='left'"
    - "string(/m:oMath/m:d/m:e/m:m/m:mr[1]/m:e[1])='1,'"
    - "string(/m:oMath/m:d/m:e/m:m/m:mr[2]/m:e[2])='x≤0'"

- id: aligned_state_space
  note: 状态空间方程两行，等号对齐，第一行带点重音
  latex: '\begin{aligned} \dot{x} &= Ax + Bu \\ y &= Cx + Du \end{aligned}'
  expect: ok
  checks:
    - "count(/m:oMath/m:eqArr/m:e)=2"
    - "boolean(/m:oMath/m:eqArr/m:e[1]/m:acc)"
    - "string(/m:oMath/m:eqArr/m:e[1]/m:r[m:rPr/m:aln])='='"
    - "string(/m:oMath/m:eqArr/m:e[2]/m:r[m:rPr/m:aln])='='"
    - "string(/m:oMath/m:eqArr/m:e[2])='y=Cx+Du'"

- id: aligned_in_brace
  note: 联立方程组，左大括号包住两行对齐的方程
  latex: '\left\{ \begin{aligned} a_1x + b_1y &= c_1 \\ a_2x + b_2y &= c_2 \end{aligned} \right.'
  expect: ok
  checks:
    - "/m:oMath/m:d/m:dPr/m:begChr/@m:val='{'"
    - "/m:oMath/m:d/m:dPr/m:endChr/@m:val=''"
    - "count(/m:oMath/m:d/m:e/m:eqArr/m:e)=2"
    - "boolean(/m:oMath/m:d/m:e/m:eqArr/m:e[2]/m:r/m:rPr/m:aln)"
    - "string(/m:oMath/m:d/m:e/m:eqArr/m:e[1]/m:sSub[1]/m:sub)='1'"

- id: unsupported_aligned_option
  note: aligned 的可选对齐参数 [t] 转不了，要报不支持，并写明是哪个环境
  latex: '\begin{aligned}[t] a &= b \\ c &= d \end{aligned}'
  expect: unsupported
  node: aligned
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest -q`

Expected: `5 failed, 38 passed`，失败的是新加的 5 个预期成功的样例。`unsupported_aligned_option` 此时已经通过，因为 Task 2 的预处理就会拒绝 `[t]` 参数。

- [ ] **Step 3: 删掉旧的 `_t_mrow`，改规则列表**

在 `latex_to_omml.py` 里，把这个方法整个删掉（连同它后面的一个空行），下面的代码块里有一个会识别括号的新版本：

```python
    def _t_mrow(self, node):
        return self.seq(list(node))
```

再把 `__init__` 里的规则列表

```python
        self._rules = [self._rule_nary, self._rule_function, self._rule_merge_runs]
```

改成

```python
        self._rules = [
            self._rule_matrix_fence,
            self._rule_nary,
            self._rule_function,
            self._rule_merge_runs,
        ]
```

- [ ] **Step 4: 追加括号、矩阵、方程组的方法**

把下面整段代码插入到 `class _Converter` 的最后一个方法 `_t_munder` 之后、`def latex_to_omml(` 之前：

```python
    # -- delimiters, matrices, equation arrays -----------------------------

    _PAIRS = {"(": ")", "[": "]", "{": "}", "|": "|", "\u2016": "\u2016"}
    _XALIGN = {"left", "center", "right"}

    @staticmethod
    def _is_fence(node, form):
        return _local(node) == "mo" and node.get("fence") == "true" and node.get("form") == form

    def _delimited(self, begin, end, content):
        props = el("dPr", el("begChr", val=begin), el("endChr", val=end))
        return el("d", props, self.container("e", content))

    def _t_mrow(self, node):
        kids = list(node)
        if len(kids) >= 2 and self._is_fence(kids[0], "prefix"):
            if self._is_fence(kids[-1], "postfix"):  # \left( ... \right)
                return [self._delimited(_text(kids[0]), _text(kids[-1]), kids[1:-1])]
            if _local(kids[-1]) == "mtable":  # cases: opening brace only
                return [self._delimited(_text(kids[0]), "", kids[1:])]
        return self.seq(kids)

    def _rule_matrix_fence(self, nodes, i):
        """pmatrix, bmatrix, vmatrix: bracket, table, bracket as three siblings."""
        if i + 2 >= len(nodes):
            return None
        opener, table, closer = nodes[i : i + 3]
        if (
            _local(opener) == "mo"
            and _local(table) == "mtable"
            and _local(closer) == "mo"
            and self._PAIRS.get(_text(opener)) == _text(closer)
        ):
            return [self._delimited(_text(opener), _text(closer), [table])], i + 3
        return None

    def _t_mtable(self, node):
        rows = []
        for row in node:
            if _local(row) != "mtr":
                self.fail(f"mtable/{_local(row)}")
            rows.append(list(row))
        width = max((len(row) for row in rows), default=0)
        aligns = [cell.get("columnalign") or "center" for cell in rows[0]] if rows else []
        aligns += ["center"] * (width - len(aligns))
        if aligns and aligns[0] == "right":
            return [self._equation_array(rows, aligns)]
        return [self._matrix(rows, width, aligns)]

    def _equation_array(self, rows, aligns):
        """aligned/split: right-aligned left part, left-aligned part after `&`."""
        if len(aligns) > 2 or (len(aligns) == 2 and aligns[1] != "left"):
            self.fail("mtable[aligned]", "only one alignment point per row is supported")
        entries = []
        for row in rows:
            content = self.seq(list(row[0]))
            if len(row) > 1:
                content += mark_alignment(self.seq(list(row[1])))
            entries.append(el("e", *content))
        return el("eqArr", *entries)

    def _matrix(self, rows, width, aligns):
        for align in aligns:
            if align not in self._XALIGN:
                self.fail(f"mtable[columnalign={align}]")
        columns = [
            el("mc", el("mcPr", el("count", val=1), el("mcJc", val=align))) for align in aligns
        ]
        table_rows = []
        for row in rows:
            cells = [self.container("e", list(cell)) for cell in row]
            cells += [el("e") for _ in range(width - len(cells))]
            table_rows.append(el("mr", *cells))
        return el("m", el("mPr", el("mcs", *columns)), *table_rows)
```

- [ ] **Step 5: 运行测试，确认通过**

Run: `uv run pytest -q`

Expected: `43 passed`。

- [ ] **Step 6: 提交**

```bash
git add src tests
git commit -m "feat(math): convert delimiters, matrices, cases and aligned" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 5: 公式预览脚本

把全部 34 个样例各放一段写进 `math_preview.docx`，供用户在 WPS 里人工看渲染。生成的文件不提交。

**Files:**
- Create: `scripts/math_preview.py`
- Create: `tests/math/test_math_preview.py`
- Modify: `.gitignore`（追加一行）

每组三段：编号和说明、LaTeX 原文（灰色等宽小字）、渲染出来的公式（`w:p` 下面放 `m:oMathPara`，里面是 `m:oMath`）。预期不支持的样例只显示红字，没有公式。测试除了数公式个数，还检查红字段落的个数正好等于预期不支持的样例数，并且用一份故意写错的样例验证「预期成功却失败」「预期不支持却成功」都会生成红字。

- [ ] **Step 1: 写失败的测试**

创建 `tests/math/test_math_preview.py`：

```python
"""The preview script must produce a docx that python-docx can reopen."""

import importlib.util
import subprocess
import sys
import zipfile
from pathlib import Path

import yaml
from docx import Document
from lxml import etree

from thesis_format.math.omml import M_NS, W_NS

ROOT = Path(__file__).resolve().parents[2]
SCRIPT = ROOT / "scripts" / "math_preview.py"
NS = {"m": M_NS, "w": W_NS}
RED_RUNS = "//w:r[w:rPr/w:color/@w:val='C00000']"


def _load_cases():
    return yaml.safe_load((ROOT / "tests" / "math" / "cases.yaml").read_text(encoding="utf-8"))


def _body(path):
    with zipfile.ZipFile(path) as archive:
        return etree.fromstring(archive.read("word/document.xml"))


def _text(body):
    return "".join(body.xpath("//w:t/text()", namespaces=NS))


def test_preview_docx_reopens_and_holds_every_formula(tmp_path):
    out = tmp_path / "math_preview.docx"
    result = subprocess.run(
        [sys.executable, str(SCRIPT), "-o", str(out)], capture_output=True, text=True
    )
    assert result.returncode == 0, result.stdout + result.stderr
    assert "0 unexpected" in result.stdout

    Document(str(out))  # must not raise

    cases = _load_cases()
    ok_count = sum(1 for c in cases if c["expect"] == "ok")
    unsupported_count = sum(1 for c in cases if c["expect"] == "unsupported")
    body = _body(out)
    assert len(body.xpath("//w:p/m:oMathPara/m:oMath", namespaces=NS)) == ok_count
    # Every expected-unsupported case shows exactly one red paragraph, and nothing
    # reports an unexpected result.
    assert len(body.xpath(RED_RUNS, namespaces=NS)) == unsupported_count
    text = _text(body)
    assert "转换失败" not in text
    assert "转换成功了" not in text


def test_unexpected_results_are_reported_in_red(tmp_path):
    spec = importlib.util.spec_from_file_location("math_preview", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    cases = [
        {"id": "ok_but_fails", "note": "n", "latex": r"\foo x", "expect": "ok"},
        {"id": "unsupported_but_works", "note": "n", "latex": "x", "expect": "unsupported"},
    ]
    out = tmp_path / "unexpected.docx"
    stats = module.build_preview(cases, out)
    assert stats == {"ok": 0, "unsupported": 0, "unexpected": 2}

    body = _body(out)
    text = _text(body)
    assert "转换失败" in text
    assert "转换成功了" in text
    assert len(body.xpath(RED_RUNS, namespaces=NS)) == 2
    Document(str(out))
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/math/test_math_preview.py -q`

Expected: `2 failed, 43 passed`。第一条是脚本不存在，返回码非 0；第二条是加载不到脚本文件。

- [ ] **Step 3: 写预览脚本**

创建 `scripts/math_preview.py`：

```python
"""Write every formula in tests/math/cases.yaml into one docx for a visual check.

Open the result in WPS (and Word if available) and compare each rendered
formula with the LaTeX source printed above it.

Usage: uv run python scripts/math_preview.py [-o math_preview.docx]
"""

from __future__ import annotations

import argparse
from pathlib import Path

import yaml
from docx import Document
from docx.oxml.ns import qn as wqn
from docx.shared import Mm, Pt, RGBColor
from lxml import etree

from thesis_format.math.latex_to_omml import UnsupportedMath, latex_to_omml
from thesis_format.math.omml import NSMAP, qn

CASES_FILE = Path(__file__).resolve().parents[1] / "tests" / "math" / "cases.yaml"
RED = RGBColor(0xC0, 0x00, 0x00)


def add_note(document, text, color=None, size=10, bold=False, font=None):
    paragraph = document.add_paragraph()
    run = paragraph.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold or None
    if color is not None:
        run.font.color.rgb = color
    if font is not None:
        run.font.name = font
    return paragraph


def add_formula(document, omath):
    """Put an m:oMath into its own paragraph as a centred display equation."""
    paragraph = document.add_paragraph()
    display = etree.Element(qn("oMathPara"), nsmap=NSMAP)
    display.append(omath)
    paragraph._p.append(display)


def build_preview(cases, path):
    document = Document()
    section = document.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    normal = document.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.element.rPr.rFonts.set(wqn("w:eastAsia"), "宋体")

    document.add_heading("LaTeX 转 Word 公式：渲染预览", level=1)
    add_note(document, "每组三行：编号和说明，LaTeX 原文，渲染出来的公式。红字表示没有渲染出公式。")

    stats = {"ok": 0, "unsupported": 0, "unexpected": 0}
    for index, case in enumerate(cases, start=1):
        add_note(document, f"{index}. {case['id']}：{case['note']}", size=11, bold=True)
        add_note(document, case["latex"], color=RGBColor(0x55, 0x55, 0x55), size=9, font="Consolas")
        expected_ok = case["expect"] == "ok"
        try:
            omath = latex_to_omml(case["latex"])
        except UnsupportedMath as exc:
            if expected_ok:
                stats["unexpected"] += 1
                add_note(document, f"转换失败（不应该失败）：{exc}", color=RED)
            else:
                stats["unsupported"] += 1
                add_note(document, f"预期不支持，已报错：{exc.node}", color=RED)
            continue
        add_formula(document, omath)
        if expected_ok:
            stats["ok"] += 1
        else:
            stats["unexpected"] += 1
            add_note(document, "预期不支持，但转换成功了", color=RED)

    document.save(str(path))
    return stats


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("-o", "--output", default="math_preview.docx", type=Path)
    args = parser.parse_args(argv)
    cases = yaml.safe_load(CASES_FILE.read_text(encoding="utf-8"))
    stats = build_preview(cases, args.output)
    print(
        f"wrote {args.output}: {stats['ok']} formulas, "
        f"{stats['unsupported']} expected-unsupported, {stats['unexpected']} unexpected"
    )
    return 1 if stats["unexpected"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
```

- [ ] **Step 4: 把预览文件加进 .gitignore**

```bash
printf '%s\n' 'math_preview.docx' >> .gitignore
```

- [ ] **Step 5: 运行测试，生成预览文件**

```bash
uv run pytest -q
uv run python scripts/math_preview.py
git status --short
```

Expected: pytest 输出 `45 passed`。脚本输出 `wrote math_preview.docx: 29 formulas, 5 expected-unsupported, 0 unexpected`。`git status --short` 里能看到 `.gitignore`、`scripts/`、`tests/math/test_math_preview.py`，没有 `math_preview.docx`。

- [ ] **Step 6: 提交**

```bash
git add .gitignore scripts tests
git commit -m "feat: add math preview script that writes all sample formulas to docx" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

---

### Task 6: 验证报告，人工检查，结论

这一任务不写代码。执行的人跑完测试，用户在 WPS 里看过渲染，两边把结果填进验证报告。报告各部分谁填、什么时候填，写在报告开头的表里，这里再说一遍：

| 报告部分 | 谁填 | 哪一步 |
|---|---|---|
| 1 执行信息、2 自动测试结果、3 失败项 | 执行计划的人 | Step 3 |
| 4 WPS 逐条核对、5 重点核对项 | 用户看，执行的人照用户说的记录，不替用户判断 | Step 5 |
| 6 结论 | 用户拍板，执行的人记录 | Step 6 |

**Files:**
- Create: `docs/reports/p1-math-feasibility.md`

- [ ] **Step 1: 创建报告模板**

创建 `docs/reports/p1-math-feasibility.md`，内容原样如下：

````markdown
---
date: 2026-12-06
plan: docs/plans/2026-12-06-p1-scaffold-and-math.md
status: 待填写
---

# P1 验证报告：LaTeX 转 Word 公式能不能自研

## 谁在哪一步填

| 部分 | 谁填 | 什么时候填 |
|---|---|---|
| 1 执行信息、2 自动测试结果、3 失败项 | 执行计划的人 | 计划 Task 6 第 3 步，`uv run pytest` 跑完之后 |
| 4 WPS 渲染逐条核对、5 重点核对项 | 用户 | 计划 Task 6 第 5 步，在 WPS 里打开 `math_preview.docx` 之后。执行的人把结果告诉用户，由用户逐条说「对」或「不对」，执行的人照实记录，不替用户判断 |
| 6 结论 | 用户拍板，执行的人记录 | 计划 Task 6 第 6 步 |

## 1 执行信息

- 执行日期：
- 执行人（用户或哪个 agent）：
- 仓库提交（`git rev-parse --short HEAD`）：
- Python 版本（`uv run python --version`）：
- latex2mathml 版本（`uv run python -c "from importlib.metadata import version; print(version('latex2mathml'))"`）：
- 预览文件用什么打开的（WPS 版本号，Word 版本号，没有 Word 就写「无」）：

## 2 自动测试结果

命令：`uv run pytest tests/math -v`

- 样例总数：34
- 预期转换成功的：29 个，实际通过：__ 个
- 预期不支持的：5 个，实际报 `UnsupportedMath` 的：__ 个
- 自动测试通过率 = 通过的样例数 / 34 = __ %

## 3 自动测试失败或意外的样例

没有失败写「无」。有的话每个一行：

| id | 现象（报错信息或哪条断言失败） | 原因 | 打算怎么办 |
|---|---|---|---|
|  |  |  |  |

## 4 WPS 渲染逐条核对

做法：`uv run python scripts/math_preview.py`，用 WPS 打开生成的 `math_preview.docx`。每条公式上面一行是 LaTeX 原文，下面是渲染出来的公式。对照原文看：结构对不对，符号有没有变，该斜体的是不是斜体，该正体的是不是正体。

「WPS 渲染」一列只填这几种：`对`、`错（意思变了）`、`差（意思没变，样子不好看）`、`不显示`。预期不支持的5条，WPS 里应该是红字提示，没有公式，填 `红字`。

| # | id | 预期 | 自动测试 | WPS 渲染 | 备注 |
|---|---|---|---|---|---|
| 1 | frac_simple | 转换成功 |  |  |  |
| 2 | frac_derivative | 转换成功 |  |  |  |
| 3 | subscript_double | 转换成功 |  |  |  |
| 4 | subsup_both | 转换成功 |  |  |  |
| 5 | sqrt_sum_squares | 转换成功 |  |  |  |
| 6 | root_cube | 转换成功 |  |  |  |
| 7 | text_unit | 转换成功 |  |  |  |
| 8 | bold_symbols | 转换成功 |  |  |  |
| 9 | mathrm_upright_subscript | 转换成功 |  |  |  |
| 10 | transfer_function | 转换成功 |  |  |  |
| 11 | unsupported_unknown_command | 预期不支持 |  |  |  |
| 12 | unsupported_binom | 预期不支持 |  |  |  |
| 13 | sum_squares | 转换成功 |  |  |  |
| 14 | sum_unary_minus | 转换成功 |  |  |  |
| 15 | sum_binary_minus | 转换成功 |  |  |  |
| 16 | integral_rms | 转换成功 |  |  |  |
| 17 | integral_fourier | 转换成功 |  |  |  |
| 18 | product_gain | 转换成功 |  |  |  |
| 19 | limit_sinc | 转换成功 |  |  |  |
| 20 | function_trig | 转换成功 |  |  |  |
| 21 | function_power | 转换成功 |  |  |  |
| 22 | function_max_subscript | 转换成功 |  |  |  |
| 23 | accent_hat | 转换成功 |  |  |  |
| 24 | accent_dots | 转换成功 |  |  |  |
| 25 | accent_vector | 转换成功 |  |  |  |
| 26 | overline_underline | 转换成功 |  |  |  |
| 27 | unsupported_function_limits_above | 预期不支持 |  |  |  |
| 28 | unsupported_overbrace | 预期不支持 |  |  |  |
| 29 | delimiter_abs_power | 转换成功 |  |  |  |
| 30 | matrix_rotation | 转换成功 |  |  |  |
| 31 | cases_piecewise | 转换成功 |  |  |  |
| 32 | aligned_state_space | 转换成功 |  |  |  |
| 33 | aligned_in_brace | 转换成功 |  |  |  |
| 34 | unsupported_aligned_option | 预期不支持 |  |  |  |

WPS 渲染通过率 = 填 `对` 的数 / 29 = __ %。其中「错（意思变了）」的个数：__（这一类最危险，见设计文档 6.3）。

## 5 重点核对项

这几项是写映射时拿不准的地方，ECMA-376 没有写死，或者 WPS 的实现可能不同。逐项填 `对` / `不对` / `没看出来`，不对的写现象。

| 项 | 对应样例 | 看什么 | 结果 | 现象 |
|---|---|---|---|---|
| 等号对齐 | aligned_state_space、aligned_in_brace | 两行的等号是不是上下对齐（用 `m:aln` 做的） |  |  |
| 重音符号 | accent_hat、accent_dots、accent_vector | 帽子、点、箭头是不是在字母正上方（用的是组合字符 U+0302、U+0307、U+0308、U+20D7） |  |  |
| 正体文字 | frac_derivative、integral_rms、text_unit | `d`、`m/s` 是不是正体（用的是 `m:nor`） |  |  |
| 无右括号 | cases_piecewise、aligned_in_brace | 左大括号是不是自动伸缩到整个矩阵或方程组的高度，右边有没有多出括号 |  |  |
| 求和上下限 | sum_squares、sum_unary_minus、sum_binary_minus | 上下限是不是在 ∑ 的正上方、正下方；负号在求和里面，`x_i-y` 的减号和 y 在求和外面 |  |  |
| 积分上下限 | integral_rms、integral_fourier | 上下限是不是在 ∫ 的右上、右下 |  |  |
| 函数名 | function_trig、function_power、limit_sinc | sin、cos、lim 是不是正体，lim 的下标是不是在正下方 |  |  |
| 矩阵 | matrix_rotation、cases_piecewise | 列对齐，括号高度 |  |  |
| 字体 | 任意一条，另看 text_unit | 数学文字是不是 Cambria Math 的样子；`\text` 里的文字（text_unit 的 m/s）是不是跟正文同一种字体，没有变成 Cambria Math |  |  |

## 6 结论

判断标准（执行前定的，改标准要写明原因）：

- 自动测试 29 个预期成功的样例全部通过，预期不支持的 5 个全部报 `UnsupportedMath`；并且
- WPS 渲染里「错（意思变了）」为 0，「不显示」为 0，「差」不超过 3 条，并且第 5 节没有「不对」的项，或者「不对」的项都能在 P2 之前用一两个小改动修好。

满足以上全部条件，选第一项。否则选第二项。

- [ ] 继续自研映射。P2 直接使用 `thesis_format.math.latex_to_omml.latex_to_omml`，遇到 `UnsupportedMath` 就保留原文并标红。
- [ ] 启用 `--math-fallback image`。P2 之前先写一份补充计划：把公式渲染成图片（需要额外依赖），自研映射只保留能通过的那部分结构。

结论写给谁、谁拍板：用户拍板。

理由（一两句话）：

## 7 已知局限

执行的人把测试和渲染中发现、但这份计划没处理的问题记在这里，带样例 id：

-
````

- [ ] **Step 2: 跑全部测试**

Run: `uv run pytest tests/math -v`

Expected: `42 passed`（`tests/math` 下的 42 条，加上 `tests/test_smoke.py` 的 3 条共 45 条）。其中 29 条 `test_converts_and_matches_structure[...]` 对应预期成功的样例，5 条 `test_unsupported_raises_with_node_and_latex[...]` 对应预期不支持的样例。

- [ ] **Step 3: 执行的人填报告第 1 到 3 节**

把日期、提交号、版本号、通过数填进去。第 2 节的数字从 Step 2 的输出里数：`test_converts_and_matches_structure` 通过几条，`test_unsupported_raises_with_node_and_latex` 通过几条。有失败的，在第 3 节每条写一行：id、现象、原因、打算怎么办。失败的样例不要为了凑通过去改断言，先弄清是映射错了还是断言写错了。

- [ ] **Step 4: 生成预览文件，交给用户**

```bash
uv run python scripts/math_preview.py
```

Expected: 输出 `wrote math_preview.docx: 29 formulas, 5 expected-unsupported, 0 unexpected`。把文件路径 仓库根目录下的 `math_preview.docx` 告诉用户，请用户用 WPS 打开。如果用户也有 Word，请两个都打开看一遍，第 1 节记录各自的版本号。

- [ ] **Step 5: 用户在 WPS 里逐条核对，执行的人记录第 4、5 节**

请用户对照每条公式上面的 LaTeX 原文看渲染结果。执行的人逐条问，把「对」「错（意思变了）」「差（意思没变，样子不好看）」「不显示」原样记进第 4 节。第 5 节的重点核对项同样由用户逐项回答。用户说不出来的，填「没看出来」，不要猜。

- [ ] **Step 6: 用户拍板，记录结论**

按报告第 6 节的判断标准算出建议选项，把理由告诉用户，由用户拍板，在两个复选框里勾一个，写一两句理由。

- 选「继续自研映射」：进入 P2。
- 选「启用 `--math-fallback image`」：不要开始 P2，先通知计划作者另写一份「公式渲染成图片」的补充计划。

- [ ] **Step 7: 提交报告**

把报告开头的 `status: 待填写` 改成 `status: 已完成`，然后提交：

```bash
git add docs/reports/p1-math-feasibility.md
git commit -m "docs: record P1 math feasibility report" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
git status --short
```

Expected: `git status --short` 没有输出（工作区干净，`math_preview.docx` 被 `.gitignore` 排除，`.venv/` 同理）。

---

## 已知局限

下面这些在计划里是有意不做的，都不是静默出错：要么抛 `UnsupportedMath`，要么在这里写明了行为。

- **直接抛 `UnsupportedMath` 的 LaTeX**：`\binom`、`\overbrace`、`\underbrace`、`\stackrel`、`\overset`、`\xrightarrow`、`\substack`、`\boxed`、`\color`、`\mathscr` 等字体、`align`、`gathered`、有两个以上对齐点的 `aligned`、带 `[t]` 参数的 `aligned` 和 `array`、`\max\limits_a^b` 这种函数名上方有上下限的写法、`\tag`、`\operatorname*`、矩阵后面直接跟上标（`\begin{bmatrix}…\end{bmatrix}^{-1}`）、未知命令、未知环境、行内的 `\\` 换行、`\!` 以外的未知间距。
- **函数名的参数**：只取后面紧跟的一个节点，或者一整组括号。`\lim_{x\to 0} f(x)` 里 `m:func` 的参数是 `f`，`(x)` 留在函数外面。排版上看不出差别，但在 Word 里选中函数时范围会比预期小。
- **大算符的操作数**：从大算符后面开始，到第一个括号外的二元 `+`、`-`、`=`、`≤`、逗号等为止。`\sum_i x_i + y` 里 `y` 在求和外面，这和 LaTeX 的约定一致。操作数开头、或紧跟在另一个运算符后面的 `+`、`-` 当作一元符号，留在操作数里：`\sum_i -x_i` 的负号在求和里面。
- **`\text` 和单个字母的 `\mathrm{d}`**：都转成 `m:nor` 的普通文本 run，不写字体，跟随文档正文字体（论文样式里设的是中文宋体、西文 Times New Roman，由 P2 的样式决定），不是 Cambria Math。其余数学文字（变量、数字、运算符、多字母的 `\mathrm{max}` 这类 `m:sty val="p"` 的数学正体）都写 Cambria Math。这个口径有测试断言（`test_math_runs_use_cambria_math_and_text_runs_follow_body_font` 和样例 `text_unit`）。
- **`\bigl(`、`\Big(` 这类固定尺寸括号**：转成普通字符，不会伸缩。`\left … \right` 会伸缩。
- **整个 P1 没有验证 Word 或 WPS 的渲染**，只验证了 OMML 的结构（lxml 断言加 XSD 校验）。最容易出问题的几处写在报告第 5 节。
- **`m:aln`、组合重音字符、`m:nor`、以 `m:m` 实现 `cases`**，都是照 ECMA-376 的元素定义和 Word 的惯例写的。ECMA-376 没有规定 WPS 怎么渲染，需要 Task 6 的人工检查来确认。
- **内联公式**：`latex_to_omml(latex, display=False)` 只改变求和上下限的位置（MathML 层面），P1 没有为内联公式做单独的样例。

---

## 自查

**1. 设计文档覆盖（§6.3、§7「公式」、§12 第一行）**

| 要求 | 在哪个任务 |
|---|---|
| 两步转换：latex2mathml 再自己映射为 OMML，不用 `MML2OMML.XSL` | Task 2 到 4 |
| 分数、上下标、根号 | Task 2 |
| 求和与积分（n-ary）、函数名、重音符号 | Task 3 |
| 括号、矩阵、`cases`、`aligned` | Task 4 |
| 文本、正体和斜体（变量斜体，函数名、单位、`\text` 正体） | Task 2（`text_unit`、`frac_derivative`、`bold_symbols`、`mathrm_upright_subscript`），Task 3（`function_*`） |
| 不支持的节点抛异常，带节点名和原文，标红留给 P2 | Task 2（`UnsupportedMath`） |
| 公式字体 Cambria Math（`\text` 例外，跟随正文字体） | Task 2（`omml.run`，有断言） |
| 30 个样例，每个有结构断言，至少 2 个预期不支持 | Task 2 到 4（评审后扩到 34 个：29 个预期成功，5 个预期不支持） |
| 人工看渲染 | Task 5、Task 6 |
| 通过率、失败原因、结论（自研还是 `--math-fallback image`） | Task 6 |
| 骨架：pyproject、src 布局、入口、冒烟测试、`.gitignore` 只追加 | Task 1 |

**2. 占位符扫描**：计划里没有「待定」「以后补」「类似 Task N」这类写法。每一步的代码都是完整内容，每个命令都给了期望输出。报告模板里的空格和 `__` 是留给执行的人填的，不是计划的占位符。

**3. 名称一致性**：`latex_to_omml`、`UnsupportedMath`（属性 `node`、`latex`、`detail`）、`_Converter` 的方法 `seq`、`node`、`container`、`need`、`fail`，以及规则函数 `_rule_merge_runs`、`_rule_nary`、`_rule_function`、`_rule_matrix_fence`，在 Task 2 到 4 里的写法一致。`omml.py` 的 `el`、`run`、`mark_alignment`、`omath`、`qn`、`NSMAP`、`M_NS`、`W_NS` 在转换器、测试、预览脚本里的用法一致。Task 2 的 `latex_to_omml.py` 里导入了 `mark_alignment`，到 Task 4 才用到，这是有意的，免得 Task 4 还要改文件头。

---

## 评审后的修订

计划初稿经过两位评审，每条意见都在临时目录里复现之后才改。

1. **大算符操作数里的一元负号**：真问题。`\sum_{i=1}^n -x_i` 初稿会让 `m:nary/m:e` 为空，负号留在求和外面。已改 `_body_end`，新增样例 `sum_unary_minus`、`sum_binary_minus`。
2. **函数名带上方限制的写法**：真问题，但现象和评审描述略有不同。`\max_a^b` 输出的是 `msubsup`，本来就能转成 `m:sSubSup`；`\max\limits_a^b` 输出 `munderover`，初稿报的错是 `munderover[3 children] (expected 2)`，看不懂。已改成抛 `UnsupportedMath`，节点名 `munderover(max)`，信息写明原因，新增样例 `unsupported_function_limits_above`。
3. **`\text` 的字体**：真问题，和「已知局限」矛盾。已改 `omml.run()`：`nor=True` 的 run 不写 `w:rPr`，其余写 Cambria Math；新增测试，`text_unit` 样例加断言，同步改了「已知局限」和报告模板里的字体核对项。
4. **`\begin{aligned}[t]`**：问题成立，但初稿的行为和评审描述不同。实测 `[t]` 不会留在正文里：latex2mathml 直接抛 `InvalidAlignmentError`，被包成 `UnsupportedMath("latex2mathml", …)`，节点名没有信息量。已在预处理里提前拒绝 `aligned` 和 `array` 的 `[`参数，节点名写成 `\begin{aligned}[`，新增样例 `unsupported_aligned_option`。
5. **测试补强**：已加。`display=False` 下 `\lim_{x\to 0}` 的结构断言；预览测试现在检查红字段落的个数等于预期不支持的样例数，没有「转换失败」「转换成功了」字样，并用一份故意写错的样例验证两种意外都会生成红字。
6. **提交署名**：不改，仍用路线图写的 `Claude Opus 5.5`。

样例总数因此从 30 个变成 34 个（29 个预期成功，5 个预期不支持）。

---

## 执行方式

计划写完并保存之后，执行时二选一：

1. **Subagent-Driven（推荐）**：每个任务派一个新的 subagent，任务之间做评审。
2. **Inline Execution**：在当前会话里用 executing-plans 分批执行，中间设检查点。

Task 6 的 Step 5、Step 6 需要用户本人在场，两种方式都要在那里停下来。
