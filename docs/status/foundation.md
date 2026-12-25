# 基础层功能地图

状态图例：`✅ 已支持` · `🟡 部分支持` · `⬜ 未支持`

- 总览：[./README.md](./README.md)

## 1. `@ooxml-inspector/xml`

设计文档：[../design/xml.md](../design/xml.md)

> 概览：`✅ 4` ｜ `⬜ 1`

| 功能项 | 状态 | 说明 |
| --- | :---: | --- |
| W3C XML 1.0 + Namespaces 校验 | ✅ | — |
| 零树同步流式拉取游标（`XmlReader`） | ✅ | — |
| 按需只读文档树（`XmlDocument` / `XmlNode`） | ✅ | — |
| UTF-8 BOM 剥离 | ✅ | — |
| UTF-16LE BOM 字节解码 | ⬜ | 当前按 UTF-8 契约拒绝 |

## 2. `@ooxml-inspector/opc`

设计文档：[../design/opc.md](../design/opc.md)

> 概览：`✅ 6`

| 功能项 | 状态 | 说明 |
| --- | :---: | --- |
| ZIP 安全解包与体积防护 | ✅ | 默认 200 MiB 解压上限 |
| OPC 路径规范化与大小写不敏感寻址 | ✅ | — |
| `[Content_Types].xml` 解析与查询 | ✅ | — |
| `*.rels` 解析与关系导航 | ✅ | — |
| `docProps/core.xml` 核心属性 | ✅ | — |
| Part 级非致命诊断模型与聚合（`PartDiagnostic` / `Package.diagnostics()`） | ✅ | 跨格式统一诊断类型与 `.rels` 诊断聚合 |

## 3. `@ooxml-inspector/formula`

设计文档：[../design/formula.md](../design/formula.md)

> 概览：`✅ 3`

| 功能项 | 状态 | 说明 |
| --- | :---: | --- |
| A1 词法扫描（`tokenizeFormula`） | ✅ | 严格不含前导 `=` |
| 只读 AST 解析（`parseFormula`） | ✅ | — |
| 无损引用偏移（`shiftFormula`） | ✅ | — |
