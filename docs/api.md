# 命令行与 Python API

[快速开始](../README.md) · [集成方式](integration.md) · [安全边界](../SECURITY.md)

## 命令索引

安装后运行 `document-skills --help` 或 `document-skills 子命令 --help`。下表省略统一的 `document-skills` 前缀。JSON 使用 UTF-8，文件名带空格时加引号，公式写入 JSON 文件。

| 用途 | 命令示例 |
| --- | --- |
| 检查运行环境 | `doctor`、`--version` |
| 创建与修改 | `create examples/report.json report.docx`、`edit report.docx revised.docx --changes patch.json` |
| 检查与验证 | `inspect budget.xlsx --sheet Budget --range A1:B4`、`validate budget.xlsx` |
| 公式审计和重算 | `audit budget.xlsx`、`recalculate budget.xlsx calculated.xlsx` |
| CSV 交换 | `csv-import in.csv in.xlsx`、`csv-export budget.xlsx out.csv --sheet Budget --range A1:B4` |
| Office 转 PDF | `render report.docx report.pdf` |
| 预览与拼图 | `preview report.pdf first.png --page 1 --width 1000`、`contact-sheet merged.pdf grid.png --pages 1-2 --cols 2` |
| 文本与目录 | `inspect report.pdf --pages 1`、`pdf-search report.pdf --query 预算` |
| 合并与提取 | `pdf-merge merged.pdf a.pdf b.pdf`、`pdf-split merged.pdf first.pdf --pages 1` |
| 旋转与删除 | `pdf-rotate merged.pdf rotated.pdf --degrees 90 --pages 1`、`pdf-delete merged.pdf rest.pdf --pages 1` |
| 页面重排 | 两页 PDF 使用 `pdf-reorder merged.pdf swapped.pdf --order 2,1` |

`pdf-merge` 先写输出路径，其他文件转换命令先写输入路径。页码从 1 开始，范围如 `1-3,5`。PDF 搜索依赖已有文本层。Office 渲染和 Excel 重算需要 LibreOffice。重算后用 `audit` 检查公式错误与缓存，再核对生成的页面。

## Python 接口

以下模块均位于 [document_skills](../document_skills/) 包中。Python API 输入 Office 内容为 `bytes`，输出生成/修改结果为 `bytes`，不自动写文件。调用方负责输出存储、授权和资源隔离。

| 模块 | 函数 | 结果 |
|---|---|---|
| `spreadsheet` | `create_xlsx(spec)` | XLSX bytes；schema 见 Excel workflows |
| `spreadsheet` | `inspect_xlsx(data, sheet=None, cell_range='A1:T50')` | sheets/cells，value/type/cached/error；范围外不检查 |
| `spreadsheet` | `edit_xlsx(data, changes)` | XLSX bytes；cell/value 或 style |
| `spreadsheet` | `csv_to_xlsx(text, sheet='Data')` | 全部按文本导入 |
| `spreadsheet` | `xlsx_to_csv(data, sheet, cell_range='A1:T50')` | CSV 字符串；使用缓存并防文本公式注入 |
| `render_word` | `render_word(title, content, styles, options=None)` | DOCX bytes |
| `word` | `inspect_docx(data)` / `edit_docx(data, changes)` | 正文段落和表格 / 保留 run 格式的修改 |
| `render_ppt` | `render_ppt(title, content, styles, ppt_options=None, *, template_bytes=None)` | PPTX bytes |
| `pptx_patch` | `inspect_pptx(data, slide_number=None)` / `patch_pptx(data, patches)` | 元素列表 / 局部修改 |
| `render` | `recalculate_xlsx(data, cancelled=lambda:False)` | LibreOffice 重算副本 |
| `spreadsheet` | `audit_xlsx(data, max_findings=200)` | 公式错误和缓存缺失报告 |
| `pdf` | `inspect_pdf(data, page_spec=None, max_chars=20000)`、`search_pdf(data, query, case_sensitive=False, max_matches=100)` | 元数据、目录、页面文本或匹配信息 |
| `pdf` | `merge_pdfs(pdf_blobs)`、`split_pdf(data, page_spec)`、`delete_pdf_pages(data, page_spec)` | 处理后的 PDF 字节 |
| `pdf` | `rotate_pdf(data, degrees, page_spec=None)`、`reorder_pdf_pages(data, order)` | 处理后的 PDF 字节 |
| `pdf` | `contact_sheet_png(data, page_spec=None, cols=2, thumb_width=600)` | 多页 PNG 拼图 |

## 文件与退出状态

读取上限 80 MiB，Office 解压总量 250 MiB、单部件 50 MiB、最多 12,000 部件；PDF 最多 200 页，合并上限 32 份，拼图上限 24 页；转换最长 180 秒。PNG 页码从 1 开始，宽度 64–4096，实际渲染还受高度 1800 限制。输出默认拒绝覆盖，`--overwrite` 才替换；同目录临时文件原子发布。命令错误输出到 stderr，退出码 1；参数错误退出码 2。

CSV 仅导出指定范围。缓存可能过期，保存后也可能为空。保留原件以便核对复杂格式。字段和编辑结构见 [Excel](../skills/excel/references/workflows.md)、[Word](../skills/word/references/workflows.md)、[PowerPoint](../skills/ppt/references/workflows.md) 和 [PDF](../skills/pdf/references/workflows.md)。
