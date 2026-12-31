# 开发与验证

[项目说明](README.md) · [接口文档](docs/api.md) · [安全报告](SECURITY.md) · [测试工作流](.github/workflows/tests.yml)

使用 Python 3.12 或更高版本。CI 覆盖 3.12、3.13 和 3.14。在仓库根目录运行以下命令。

```sh
python -m venv .venv
. .venv/bin/activate
python -m pip install -e '.[dev]'
python -m pytest -q
ruff check .
python -m build
python -m zipfile -l dist/*.whl
```

- 安装 LibreOffice 和所需字体后，测试会实际执行 PDF 转换和公式重算。缺少运行环境时报告跳过的项目。
- 增加回归测试时核对输出和应保留的原始内容。仅使用合成数据。禁止提交私人文件、凭据和构建产物。
- 修改接口时同步 [API 索引](docs/api.md)和对应技能的工作流说明。检查本次构建的 wheel 中 Word、PPT、Excel、PDF 各有一个 `SKILL.md` 和 `references/workflows.md`。若已有多个 wheel，请将最后一条命令改为本次构建的完整路径。
- CI 只验证并构建。对外发布前按[安全说明](SECURITY.md)检查仓库内容和历史。
- 提交遵循 Conventional Commits，正文用无序列表逐条写明修改及验证结果。
