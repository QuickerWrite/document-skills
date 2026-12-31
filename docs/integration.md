# 集成方式

[快速开始](../README.md) · [命令与 Python 接口](api.md) · [安全边界](../SECURITY.md)

| 场景 | 使用方式 |
| --- | --- |
| 本地批处理 | `document-skills` 接收路径，输出文件默认拒绝覆盖。 |
| 应用内生成与检查 | Python 函数接收结构化参数或文件字节。应用负责输入授权、资源限制和结果保存。 |
| 单次 Office 转 PDF | `qw-documents-worker` 从标准输入接收文件字节，成功时把 PDF 写到标准输出。 |

## 独立转换进程

先安装 LibreOffice 和文档所需字体。下面的示例使用独立临时目录，防止 Shell 重定向覆盖原件。成功后再把结果交给下游。

```sh
workdir="$(mktemp -d)" || exit 1
qw-documents-worker --format docx < report.docx > "$workdir/report.pdf" &&
  document-skills validate "$workdir/report.pdf"
```

`--format` 接受 `docx`、`pptx` 和 `xlsx`。调用方应检查退出码并分开收集标准错误。非零退出时丢弃临时输出。

## 接入业务系统

通用工具不启动后台服务，不访问业务 API 或数据库。适配层负责文件 ID、权限、队列、配额、确认和审计。多租户转换使用无网络、非 root、只读根文件系统和有配额的临时目录。

部署时固定审核过的版本或源码提交。升级前在隔离环境验证示例、实际转换和字体，检查打包的技能文件，参见[开发与验证](../CONTRIBUTING.md)。
