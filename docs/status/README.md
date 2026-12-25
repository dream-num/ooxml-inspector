# 模块功能现状总览

本文档汇总 `ooxml-inspector` 各工作区包在当前主干上的功能实现现状。各包的架构分层与职责边界见 [../design/architecture.md](../design/architecture.md) 及对应模块设计文档，规范术语见 [../../CONTEXT.md](../../CONTEXT.md)。

## 工作区包总览

| 包 | 层级 | 覆盖标准 / 职责 | 功能地图 |
| --- | --- | --- | --- |
| [`@ooxml-inspector/xml`](../../packages/xml/README.md) | 基础层 | W3C XML 1.0 + Namespaces 流式拉取游标与按需只读树 | [foundation.md](./foundation.md#1-ooxml-inspectorxml) |
| [`@ooxml-inspector/opc`](../../packages/opc/README.md) | 基础层 | ECMA-376 Part 2 OPC 容器、路径规范化、`[Content_Types].xml`、`*.rels`、`core.xml` 与跨格式 `PartDiagnostic` 底座 | [foundation.md](./foundation.md#2-ooxml-inspectoropc) |
| [`@ooxml-inspector/formula`](../../packages/formula/README.md) | 基础层 | ECMA-376 §18.17 SpreadsheetML 公式词法、只读 AST 与无损引用偏移 | [foundation.md](./foundation.md#3-ooxml-inspectorformula) |
| [`@ooxml-inspector/drawingml`](../../packages/drawingml/README.md) | 内部共享层 | DrawingML Main（`a:`）、Charts（`c:`/`cx:`/`cs:`/`cdr:`）、Diagrams（`dgm:`/`dsp:`）流式解析 | [drawingml.md](./drawingml.md) |
| [`@ooxml-inspector/xlsx`](../../packages/xlsx/README.md) | 格式层 | Excel（`.xlsx` / `.xlsm` / `.xltx`）三层只读检查（Part Model + Facade + XML Tree） | [xlsx.md](./xlsx.md) |
| [`@ooxml-inspector/pptx`](../../packages/pptx/README.md) | 格式层 | PowerPoint（`.pptx` / `.pptm` / `.potx`）三层只读检查（Part Model + Facade + XML Tree） | [pptx.md](./pptx.md) |
| [`@ooxml-inspector/docx`](../../packages/docx/README.md) | 格式层 | Word（`.docx`）三层只读检查（主文档、段落/运行段、表格、样式/编号、页眉页脚、主题、绘图与 Facade） | [docx.md](./docx.md) |
| [`ooxml-inspector`](../../packages/ooxml-inspector/README.md) | 总入口 | 聚合导出全部公开格式包与基础包入口（对称子路径与全套公开错误类） | — |

## 状态图例

- `✅` 已支持：当前主干已实现该模块的主要结构与常见场景。
- `🟡` 部分支持：核心路径已实现，存在明确未覆盖的子特性。
- `⬜` 未支持：当前无专用类型化模型或门面，仍可通过所属 Part 的 `xmlDocument()` 或 `rawPackage` 无损访问原始数据。
- `—` 无独立门面（用于格式包的 Facade 列，表示直接通过 `.parts.*` 读取 Part Model）。
