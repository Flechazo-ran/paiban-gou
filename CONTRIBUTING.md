# 贡献指南

排版狗（paiban-gou）欢迎新学校的配置、问题报告和格式规则的修正。

## 目录结构

```text
SKILL.md、agents/openai.yaml   给 AI 助手的 skill，在仓库根目录；改了流程要同步改 README
src/paiban_gou/                 命令行程序
schools/<学校id>/<学位>/        学校配置，学位是 bachelor、master 或 phd
examples/demo/                  示例初稿和生成脚本
examples/bigc-sample/           Markdown 示例论文
scripts/validate_skill.py       skill 自检，只用标准库，CI 的 skill 任务运行它
tests/                          测试
docs/                           设计、计划、验收记录（写于更名前，正文不改）
```

## 新增一所学校

不改代码，只加一份配置（超出现有功能范围的格式要求另说，需要先开 issue 讨论）：

1. 新建 `schools/<学校id>/<学位>/`，把 `schools/bigc/master/` 里的文件复制进去。学校id 用小写拼音或英文缩写（同一所学校的几份配置放在同一个学校id 下面）；学位文件夹只能叫 `bachelor`（本科）、`master`（硕士）或 `phd`（博士），`tests/test_schools.py` 会检查。配置名就是这两级文件夹名，比如 `bigc/master`，`paiban-gou schools` 里显示的也是它。一份配置文件夹里一定有 `profile.yaml`，它引用的 `declaration_file` 放在同一个文件夹里。
2. 改 `profile.yaml`：页面、字体、页眉页码、各种样式、编号格式、目录、前后部分的顺序。字号可以写号数（小四）或磅，长度可以写 mm、cm、pt、字符；写错的键会报错并指出行号。每个参数在注释里写明出处（学校规范的第几条或模板的哪一页）。**规范和模板文字说明里写了的，以它们为准；没写的，按学位论文的一般格式，并在注释里说明。**
   `numbering.figure` / `table` / `equation` 决定编号范围：格式里有 `{chapter}`（`图{chapter}-{n}`）按章编号，每章和每个附录从 1 重新数；没有（`图{n}`、`（{n}）`）全文连续编号，附录接着正文往下数。三者各自判断，格式里一定要有 `{n}`。学校不要求公式编号时，`equation` 写 `null`（只有公式支持，图和表还不支持不编号）。注释里写明学校规范的出处（第几条）。
   `numbering.table_continued` 写续表标题的写法（`{label}` 是「表4.1」，`{number}` 是「4.1」，`{title}` 是表题文字），续表标题和表题的样式不一样时再加 `styles.table_continued`。学校规定放得下一页的表不能拆开时，`table.keep_whole_up_to` 写 1；没有规定就不写（默认 0.25，只有短表整张挪）。`table.width` 写 `text`，Word 初稿里的三线表就和版心同宽（居中，各列按原来的比例缩放）；不写是 `keep`，表格保持初稿里自己的宽度。写 `text` 要在注释里说明依据（规范或模板的示例表有多宽，或用户的要求）。
   开头的 `match` 写用户会怎么称呼这份配置：`names` 第一个写学校全称，后面写简称、英文缩写；`degree` 写本科、硕士或博士；`kinds` 写这份配置适用的学术、专业学位。用户用 `--school 武科大学硕` 这样的中文就靠它找到配置，`tests/test_schools.py` 检查每份配置都写了。
3. 改 `declaration.example.yaml`：只放声明页的结构（标题、段落位置、签名行、日期行的对齐和空白），**不要放学校声明的原文**，原文处写 `【请从学校模板复制……见 README】` 这样的占位（程序按这个格式认占位，build 会用红字写入并警告，check 报错）。使用者自己的原文怎么提供见 README 的「声明页原文」一节。测试里需要完整声明页时，`tests/conftest.py` 会把占位换成一句假的话，不要在测试里写学校原文。
4. 运行 `uv run pytest`。`tests/test_school_profiles.py` 会用示例论文按你的配置生成文档，再用同一份配置检查，错误数必须是 0。
5. 在 WPS 或 Word 里打开生成的文档，更新域，对照学校规范看一遍，在拉取请求里写清楚核对了什么。

## 不要提交的东西

- 学校的规范、模板原件、学校声明页的原文、国家标准的 PDF 或 Word 文件，有版权。`.gitignore` 排除了所有位置的 `.docx`、`.doc`、`.pdf`，所以 `git add` 默认加不进去（`git add -f` 能强行加入）。唯一的例外是 `examples/demo/示例初稿.docx`：它是虚构的示例，由 `examples/demo/make_demo.py` 生成，`tests/test_demo.py` 检查仓库里的文件和脚本生成的一致，改了生成器就重新运行脚本再提交。`tests/test_repo_boundary.py` 在 `uv run pytest` 和 CI 里检查已提交的文件，发现这三种后缀（上面那一个除外）就让测试失败；它不会在你提交时拦住。确实要提交某个文件时，在 `.gitignore` 里用 `!路径` 放行，并在拉取请求里说明原因，同时改这个测试。
- 你自己的论文初稿和排版结果。
- 密码、令牌。

## 开发

```bash
uv sync
uv run pytest
```

- 测试用的 docx 由代码生成，不提交二进制文件（示例初稿除外，见上）。
- 测试核对给用户的提示（警告、检查报告、命令的输出）时，用 `tests/wording.py` 的 `says` 只核对它说到的要点（编号、块号、标签、要用户做什么），不核对整句，改措辞就不用改测试。写进论文的内容（标题、页眉、声明页、续表标题、改过编号的正文）照旧逐字核对。
- 改了 `SKILL.md`、README 里的安装口令或仓库地址后，运行 `python3 scripts/validate_skill.py`。
- 渲染测试（`pytest -m render`）需要 LibreOffice 和开源中文字体，本机一般没有，只在 CI 里跑。
- 改了格式规则，要同时说明依据，并让 `check` 对 `build` 生成的文档仍然零错误。

## 提交说明

英文，Conventional Commits 格式：`feat(check): …`、`fix(build): …`、`docs: …`、`test: …`、`chore: …`、`ci: …`。一次提交做一件事。
