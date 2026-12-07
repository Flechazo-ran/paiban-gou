---
date: 2026-12-06
plan: docs/plans/2026-12-06-p1-scaffold-and-math.md
status: 已完成
---

> 项目已更名为排版狗（paiban-gou），本文写于更名前，文中的 thesis-format 指的就是它。

# P1 验证报告：LaTeX 转 Word 公式能不能自研

## 谁在哪一步填

| 部分 | 谁填 | 什么时候填 |
|---|---|---|
| 1 执行信息、2 自动测试结果、3 失败项 | 执行计划的人 | 计划 Task 6 第 3 步，`uv run pytest` 跑完之后 |
| 4 WPS 渲染逐条核对、5 重点核对项 | 用户 | 计划 Task 6 第 5 步，在 WPS 里打开 `math_preview.docx` 之后。执行的人把结果告诉用户，由用户逐条说「对」或「不对」，执行的人照实记录，不替用户判断 |
| 6 结论 | 用户拍板，执行的人记录 | 计划 Task 6 第 6 步 |

## 1 执行信息

- 执行日期：2026-12-06
- 执行人（用户或哪个 agent）：Claude Code（Task 1～5 由子任务实现，本报告由主会话填写）
- 仓库提交（`git rev-parse --short HEAD`）：b93bd87
- Python 版本（`uv run python --version`）：3.12.13
- latex2mathml 版本（`uv run python -c "from importlib.metadata import version; print(version('latex2mathml'))"`）：3.81.1
- 预览文件用什么打开的（WPS 版本号，Word 版本号，没有 Word 就写「无」）：WPS 12.1.29697（macOS）；Word：无

## 2 自动测试结果

命令：`uv run pytest tests/math -v`

- 样例总数：34
- 预期转换成功的：29 个，实际通过：29 个
- 预期不支持的：5 个，实际报 `UnsupportedMath` 的：5 个
- 自动测试通过率 = 通过的样例数 / 34 = 100 %

## 3 自动测试失败或意外的样例

没有失败写「无」。有的话每个一行：

无

## 4 WPS 渲染逐条核对

做法：`uv run python scripts/math_preview.py`，用 WPS 打开生成的 `math_preview.docx`。

记录方式：用户 2026-12-06 在 WPS 12.1.29697 里看完后整体答复「除了那些预期不支持的，都做的不错」，没有指出任何一条有问题。所以下表 29 条预期成功的都记为 `对`，5 条预期不支持的记为 `红字`。用户没有逐条单独回答。每条公式上面一行是 LaTeX 原文，下面是渲染出来的公式。对照原文看：结构对不对，符号有没有变，该斜体的是不是斜体，该正体的是不是正体。

「WPS 渲染」一列只填这几种：`对`、`错（意思变了）`、`差（意思没变，样子不好看）`、`不显示`。预期不支持的5条，WPS 里应该是红字提示，没有公式，填 `红字`。

| # | id | 预期 | 自动测试 | WPS 渲染 | 备注 |
|---|---|---|---|---|---|
| 1 | frac_simple | 转换成功 | 通过 | 对 |  |
| 2 | frac_derivative | 转换成功 | 通过 | 对 |  |
| 3 | subscript_double | 转换成功 | 通过 | 对 |  |
| 4 | subsup_both | 转换成功 | 通过 | 对 |  |
| 5 | sqrt_sum_squares | 转换成功 | 通过 | 对 |  |
| 6 | root_cube | 转换成功 | 通过 | 对 |  |
| 7 | text_unit | 转换成功 | 通过 | 对 |  |
| 8 | bold_symbols | 转换成功 | 通过 | 对 |  |
| 9 | mathrm_upright_subscript | 转换成功 | 通过 | 对 |  |
| 10 | transfer_function | 转换成功 | 通过 | 对 |  |
| 11 | unsupported_unknown_command | 预期不支持 | 报 UnsupportedMath | 红字 |  |
| 12 | unsupported_binom | 预期不支持 | 报 UnsupportedMath | 红字 |  |
| 13 | sum_squares | 转换成功 | 通过 | 对 |  |
| 14 | sum_unary_minus | 转换成功 | 通过 | 对 |  |
| 15 | sum_binary_minus | 转换成功 | 通过 | 对 |  |
| 16 | integral_rms | 转换成功 | 通过 | 对 |  |
| 17 | integral_fourier | 转换成功 | 通过 | 对 |  |
| 18 | product_gain | 转换成功 | 通过 | 对 |  |
| 19 | limit_sinc | 转换成功 | 通过 | 对 |  |
| 20 | function_trig | 转换成功 | 通过 | 对 |  |
| 21 | function_power | 转换成功 | 通过 | 对 |  |
| 22 | function_max_subscript | 转换成功 | 通过 | 对 |  |
| 23 | accent_hat | 转换成功 | 通过 | 对 |  |
| 24 | accent_dots | 转换成功 | 通过 | 对 |  |
| 25 | accent_vector | 转换成功 | 通过 | 对 |  |
| 26 | overline_underline | 转换成功 | 通过 | 对 |  |
| 27 | unsupported_function_limits_above | 预期不支持 | 报 UnsupportedMath | 红字 |  |
| 28 | unsupported_overbrace | 预期不支持 | 报 UnsupportedMath | 红字 |  |
| 29 | delimiter_abs_power | 转换成功 | 通过 | 对 |  |
| 30 | matrix_rotation | 转换成功 | 通过 | 对 |  |
| 31 | cases_piecewise | 转换成功 | 通过 | 对 |  |
| 32 | aligned_state_space | 转换成功 | 通过 | 对 |  |
| 33 | aligned_in_brace | 转换成功 | 通过 | 对 |  |
| 34 | unsupported_aligned_option | 预期不支持 | 报 UnsupportedMath | 红字 |  |

WPS 渲染通过率 = 填 `对` 的数 / 29 = 100 %。其中「错（意思变了）」的个数：0（这一类最危险，见设计文档 6.3）。

## 5 重点核对项

这几项是写映射时拿不准的地方，ECMA-376 没有写死，或者 WPS 的实现可能不同。逐项填 `对` / `不对` / `没看出来`，不对的写现象。

用户整体确认渲染没有问题，没有逐项单独回答，所以这里记为「对（整体确认）」。

| 项 | 对应样例 | 看什么 | 结果 | 现象 |
|---|---|---|---|---|
| 等号对齐 | aligned_state_space、aligned_in_brace | 两行的等号是不是上下对齐（用 `m:aln` 做的） | 对（整体确认） |  |
| 重音符号 | accent_hat、accent_dots、accent_vector | 帽子、点、箭头是不是在字母正上方（用的是组合字符 U+0302、U+0307、U+0308、U+20D7） | 对（整体确认） |  |
| 正体文字 | frac_derivative、integral_rms、text_unit | `d`、`m/s` 是不是正体（用的是 `m:nor`） | 对（整体确认） |  |
| 无右括号 | cases_piecewise、aligned_in_brace | 左大括号是不是自动伸缩到整个矩阵或方程组的高度，右边有没有多出括号 | 对（整体确认） |  |
| 求和上下限 | sum_squares、sum_unary_minus、sum_binary_minus | 上下限是不是在 ∑ 的正上方、正下方；负号在求和里面，`x_i-y` 的减号和 y 在求和外面 | 对（整体确认） |  |
| 积分上下限 | integral_rms、integral_fourier | 上下限是不是在 ∫ 的右上、右下 | 对（整体确认） |  |
| 函数名 | function_trig、function_power、limit_sinc | sin、cos、lim 是不是正体，lim 的下标是不是在正下方 | 对（整体确认） |  |
| 矩阵 | matrix_rotation、cases_piecewise | 列对齐，括号高度 | 对（整体确认） |  |
| 字体 | 任意一条，另看 text_unit | 数学文字是不是 Cambria Math 的样子；`\text` 里的文字（text_unit 的 m/s）是不是跟正文同一种字体，没有变成 Cambria Math | 对（整体确认） |  |

## 6 结论

判断标准（执行前定的，改标准要写明原因）：

- 自动测试 29 个预期成功的样例全部通过，预期不支持的 5 个全部报 `UnsupportedMath`；并且
- WPS 渲染里「错（意思变了）」为 0，「不显示」为 0，「差」不超过 3 条，并且第 5 节没有「不对」的项，或者「不对」的项都能在 P2 之前用一两个小改动修好。

满足以上全部条件，选第一项。否则选第二项。

- [x] 继续自研映射。P2 直接使用 `thesis_format.math.latex_to_omml.latex_to_omml`，遇到 `UnsupportedMath` 就保留原文并标红。
- [ ] 启用 `--math-fallback image`。P2 之前先写一份补充计划：把公式渲染成图片（需要额外依赖），自研映射只保留能通过的那部分结构。

结论写给谁、谁拍板：用户拍板。

理由（一两句话）：自动测试 29/29 转换成功、5/5 报不支持；用户在 WPS 里没有发现错误或显示异常，满足第 6 节的全部条件。代码审核发现的边界问题已在 ad8d8da～d8f2995 修复并复审通过。

## 7 已知局限

执行的人把测试和渲染中发现、但这份计划没处理的问题记在这里，带样例 id：

- 代码审核（2026-12-06）发现并修掉的「转换成功但意思变了」问题：大算符操作数遇到 `|…|`、`k!-1`、`\subset` 等关系符时边界错误；花括号不配对不报错；`(a+b)^2` 上标挂在右括号上；`\mathrm{d}` 用了正文字体。修复提交 ad8d8da、bfc7d75、169eeb1、9c3b453、d8f2995，新增样例 35～75（第 4 节表格只核对 1～34）。
- `\sin(x)^2` 输出为 sin((x)²)，TeX 惯例通常理解为 (sin x)²。修复前就存在，未处理，论文里建议写成 `\sin^2 x`。
- `\sum_i a_i \bmod n` 会把 `mod n` 吸进求和体，未处理。
- `\Big(` 这类固定尺寸括号命令一律报不支持，用 `\left( … \right)` 代替。
