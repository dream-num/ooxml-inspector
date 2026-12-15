# ooxml-inspector

[English](./README.md) | 中文

面向程序化读取、单元测试、评测系统与导出检查的纯 TypeScript 只读 OOXML 检查库（当前聚焦 `.xlsx`）。

## 核心特点

- **纯只读，不做写入**：专注于准确读取与检查，不承担文件写入、公式求值或排版渲染，保持模型轻量且无副作用。
- **领域语义与 `rawXml` / `rawPackage` 并存**：每个领域对象（`Workbook`、`Sheet`、`Row`、`Col`、`Cell`、`CellFormula`、`SheetDimension`、`MergeCell`、`SheetFormatPr` 等）直接暴露解析后的业务语义，同时通过 `rawXml` 保留对应的底层 `XmlDocument` / `XmlNode`；即使遇到尚未建模的 OOXML 特性或扩展 Part，也可直接通过 `rawXml` 与 `wb.rawPackage` 检查。
- **纯 TypeScript，无原生依赖**：仅依赖轻量纯 JS 底层库（`saxes`、`fflate`），不依赖 .NET 或本地编译工具链，可直接运行在 Node.js 20+、Bun 与现代浏览器中。
- **按标准严格分层**：每个包对应单一规范边界（`@ooxml-inspector/xml` → `@ooxml-inspector/opc` → `@ooxml-inspector/xlsx`），解析规则结合 ECMA-376 规范条款与真实 Microsoft Excel 样张双重验证。

## 与现有方案的差异

- **对比常规读写库（`openpyxl`、`SheetJS`、`exceljs`、`calamine` 等）**：
  - 这类库面向业务取数与编辑，通常会丢弃或折叠底层 XML 细节（如单元格 `cm`/`vm`、`f/@t` 与 `f/@ref`、缓存空字符串 `<v/>` 与未缓存公式的区分、`row/@customHeight`、`x14` 扩展、`<mc:AlternateContent>` 分支）。
  - 对于读写库**尚未支持的新特性或扩展特性**（例如动态数组 `xl/metadata.xml`、迷你图、自定义 `extLst` 等），其 API 往往完全无法检查或直接忽略，测试与评测脚本只能退回手写 ZIP + XML 解析。`ooxml-inspector` 通过在每个领域对象上透传 `rawXml` 与 `rawPackage`，确保未建模特性依然可在同一套解析树上精确检查。
- **对比手写 ZIP 解包加正则或通用 XML 解析**：容易受属性顺序、命名空间前缀、Strict/Transitional 变体和相对 `.rels` 路径影响，且维护成本高。
- **对比 `.NET OpenXmlValidator`**：强绑定 .NET 生态，难以轻量嵌入 TypeScript/Node 的单测与评测流程。

## 包结构

格式包对外提供单入口并在内部组合底层包；底层基础包也独立发布，支持直接检查 OPC 容器或 XML 树。

| 层级 | 包名 | 职责 | 版本 |
| --- | --- | --- | --- |
| 总入口 | [`ooxml-inspector`](./packages/ooxml-inspector/README.zh-CN.md) | 顶层统一入口包（当前仅导出 `.xlsx`，`.docx` 与 `.pptx` 尚未支持） | `0.1.0` |
| 格式层 | [`@ooxml-inspector/xlsx`](./packages/xlsx/README.zh-CN.md) | Excel（`.xlsx` / `.xlsm` / `.xltx`）只读检查单入口（`openWorkbook`）：`Workbook`、`Sheet`、`SheetDimension`、`SheetFormatPr`、`Col`、`Row`、稀疏 `Cell`、`CellFormula`、`MergeCell` 与 `rawXml` | `0.1.0` |
| 基础层 | [`@ooxml-inspector/opc`](./packages/opc/README.zh-CN.md) | 纯 ECMA-376 Part 2 OPC 容器：ZIP 解包、Part 路径、`[Content_Types].xml`、`.rels` 关系图 | `0.1.0` |
| 基础层 | [`@ooxml-inspector/xml`](./packages/xml/README.zh-CN.md) | 纯 W3C XML 1.0 + 命名空间只读树（`XmlDocument`、`XmlNode`），全仓库唯一 XML 读取底座 | `0.1.0` |

## 快速开始

在单元测试、评测脚本或导出检查中，直接安装 `ooxml-inspector`（或单独安装 `@ooxml-inspector/xlsx`），无需手动拼接底层 OPC 或 XML：

```bash
pnpm add ooxml-inspector
```

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(exportedBytes);
const sheet = wb.sheet('Summary');

if (sheet) {
    // 读取解析后的工作表布局与单元格语义
    console.log(sheet.dimension?.ref);
    console.log(sheet.mergeCells.map((m) => m.ref));
    console.log(sheet.col(1)?.width, sheet.row(2)?.height, sheet.row(2)?.customHeight);

    const cell = sheet.cell('C1');
    console.log(cell?.valueType, cell?.value, cell?.formula);

    // 核对底层 XML 属性或尚未建模的扩展特性时，直接访问 rawXml / rawPackage
    console.log('cm:', cell?.rawXml.attr('cm'));
    console.log('has metadata part:', wb.rawPackage.part('/xl/metadata.xml') !== undefined);
}
```

## 本地开发与验证

```bash
pnpm install
pnpm check       # Biome 代码规范与格式检查
pnpm build       # 构建全部工作区子包
pnpm typecheck   # TypeScript 类型检查
pnpm test        # 单元测试与真机 Excel 样张集成测试
```

## 文档索引

- 领域术语表：[CONTEXT.md](./CONTEXT.md)
- 整体架构与分层原则：[docs/design/architecture.md](./docs/design/architecture.md)
- 模块设计：[xml.md](./docs/design/xml.md) · [opc.md](./docs/design/opc.md) · [xlsx/README.md](./docs/design/xlsx/README.md)
- OOXML 规范调研与 Excel 实测档案：`docs/research/`
- 开发与协作指引：[AGENTS.md](./AGENTS.md)

## 许可

[MIT](./LICENSE)
