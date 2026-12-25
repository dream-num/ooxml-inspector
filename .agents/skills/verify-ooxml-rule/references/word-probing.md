# Word 真机实测与样张脱敏操作参考

供 [`verify-ooxml-rule`](../SKILL.md) 在 Word（`.docx`）实测（步骤 2–3）与入库前脱敏（步骤 4）按需读取。

## 1. macOS 重存与只读探测（`word-roundtrip.sh`）

对自己构造、已检查且无外部连接的可信无宏 `.docx` 样张，运行配套脚本：

```bash
# 标准重存：保留 before.docx 与重存后的 after.docx
bash .agents/skills/verify-ooxml-rule/scripts/word-roundtrip.sh <样张.docx>

# 只读探测：验证能否无修复弹窗打开并输出版本与段落统计，不保存
bash .agents/skills/verify-ooxml-rule/scripts/word-roundtrip.sh --no-save <样张.docx>

# 冷启动或大文档调大超时（默认 45 秒，也可用 WORD_ROUNDTRIP_TIMEOUT 覆盖）
bash .agents/skills/verify-ooxml-rule/scripts/word-roundtrip.sh --timeout 60 <样张.docx>
```

- **脚本行为与输出约定**：
  - 标准输出首行固定为 `scratch=<dir>`，随后打印本机 Word 完整版本号与构建号（如 `word_version=16.118.1 (16.118.26121929)`）；
  - 通过 LaunchServices（`open -g -a "Microsoft Word"`）授权打开独立副本，将 Word 返回的 HFS 路径转为 POSIX 路径核对后执行标脏原位保存与关闭，不修改原件；
  - 目录内保留原件 `before.docx` 与重存件 `after.docx`（`--no-save` 模式下仅保留 `before.docx`）；
  - 拒绝含宏 `.docm` / `.dotm` 文件。
- **单机独占与串行**：同一时间只允许一个任务操作本机 Word 实例，可能触发修复弹窗的异常样张单独运行。

## 2. 样张入库前脱敏核查清单

确认原件未改动，入库任何新 `.docx` 样张（含重存件）前解包检查以下常见泄密点，替换后重新验证目标行为与 XML 结构：

| 常见位置 | 需核查字段 / 内容 |
| --- | --- |
| `docProps/core.xml` | `dc:creator`、`cp:lastModifiedBy`（可用 `fixture` 等占位名替换） |
| `docProps/app.xml` | `Company`、`Manager`（除非该字段本身属于测试目标） |
| `word/comments*.xml`、`word/people.xml` | `w:author`、`w:initials`、`w:userId`、邮箱或账号标识 |
| `word/document.xml` 及页眉/页脚/脚注中的修订标记 | `w:ins` / `w:del` / `*Change` 上的 `w:author` |
| 所有 `_rels/*.rels` 与嵌入对象 | 本机绝对路径（`/Users/...`、`C:\...`、`file://...`）与内部域名/URL |

未观察到的界面或平台状态显式标为 `未实测`。调研脚本与实测数据的入库约定见 [研究档案规范](../../../../docs/research/README.md)。
