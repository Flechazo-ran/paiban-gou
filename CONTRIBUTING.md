# 贡献指南

## 新增一所学校

不改代码，只加一份配置（超出现有功能范围的格式要求另说，需要先开 issue 讨论）：

1. 复制 `schools/bigc/` 为 `schools/<学校名>/`，目录名用小写拼音或英文缩写。
2. 改 `profile.yaml`：页面、字体、页眉页码、各种样式、编号格式、目录、前后部分的顺序。每个参数在注释里写明出处（学校规范的第几条或模板的哪一页）。**规范和模板文字说明里写了的，以它们为准；没写的，按学位论文的一般格式，并在注释里说明。**
3. 改 `declaration.yaml`：声明页原文，逐字照学校提供的文本，不要改写。
4. 运行 `uv run pytest`。`tests/test_school_profiles.py` 会用示例论文按你的配置生成文档，再用同一份配置检查，错误数必须是 0。
5. 在 WPS 或 Word 里打开生成的文档，更新域，对照学校规范看一遍，在拉取请求里写清楚核对了什么。

## 不要提交的东西

- 学校的规范、模板原件、国家标准的 PDF 或 Word 文件，有版权。`.gitignore` 排除了所有位置的 `.docx`、`.doc`、`.pdf`，所以 `git add` 默认加不进去（`git add -f` 能强行加入）。`tests/test_repo_boundary.py` 在 `uv run pytest` 和 CI 里检查已提交的文件，发现这三种后缀就让测试失败；它不会在你提交时拦住。确实要提交某个文件时，在 `.gitignore` 里用 `!路径` 放行，并在拉取请求里说明原因，同时改这个测试。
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
