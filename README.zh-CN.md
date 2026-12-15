# ooxml-inspector

[English](./README.md) | 中文

面向程序化读取、单元测试、评测系统与导出检查的纯 TypeScript 只读 OOXML 检查库（当前聚焦 `.xlsx`）。

## 核心特点

- **纯只读，不做写入**：专注于准确读取与检查，不承担文件写入、公式求值或排版渲染，保持模型轻量且无副作用。
- **流式纯数据模型 + Part 级按需 `rawXml()`**：底层通过 `XmlReader` 流式直出 1:1 忠实于 OOXML 规范的纯数据模型（`WorkbookPart`、`SharedStringsPart`、`StylesPart`、`WorksheetPart`、`TablePart`、`CommentsPart` 等），不在每个子元素上常驻 `XmlNode`；Part 级对象统一提供按需懒解析缓存的 `rawXml(): XmlDocument` 并配合 `wb.rawPackage`，未建模特性与私有扩展（`<extLst>` 等）仍可直接检查。
- **忠实模型与 Facade 分离**：Layer 1 无损保留原始 XML 属性与省略状态（`undefined`）；Layer 2（`Workbook`、`Sheet`、`resolveCellValue()`）基于内存模型提供跨 Part 语义查询。
- **纯 TypeScript，无原生依赖**：仅依赖轻量纯 JS 底层库（`saxes`、`fflate`），不依赖 .NET 或本地编译工具链，可直接运行在 Node.js 20+、Bun 与现代浏览器中。
- **按标准严格分层**：每个包对应单一规范边界（`@ooxml-inspector/xml` → `@ooxml-inspector/opc` → `@ooxml-inspector/xlsx`），解析规则结合 ECMA-376 规范条款与真实 Microsoft Excel 样张双重验证。

## 与现有方案的差异

- **对比常规读写库（`openpyxl`、`SheetJS`、`exceljs`、`calamine` 等）**：
  - 这类库面向业务取数与编辑，通常会丢弃或折叠底层 XML 细节（如单元格 `cm`/`vm`、`f/@t` 与 `f/@ref`、缓存空字符串 `<v/>` 与未缓存公式的区分、`row/@customHeight`、`x14` 扩展、`<mc:AlternateContent>` 分支）。
  - 对于读写库**尚未支持的新特性或扩展特性**（例如动态数组 `xl/metadata.xml`、迷你图、自定义 `extLst` 等），其 API 往往完全无法检查或直接忽略，测试与评测脚本只能退回手写 ZIP + XML 解析。`ooxml-inspector` 通过忠实的 Part 模型与 Part 级按需 `rawXml()` / `rawPackage`，确保未建模特性依然可在同一套解析体系上精确检查。
- **对比手写 ZIP 解包加正则或通用 XML 解析**：容易受属性顺序、命名空间前缀、Strict/Transitional 变体和相对 `.rels` 路径影响，且维护成本高。
- **对比 `.NET OpenXmlValidator`**：强绑定 .NET 生态，难以轻量嵌入 TypeScript/Node 的单测与评测流程。

## 包结构

格式包对外提供单入口并在内部组合底层包；底层基础包也独立发布，支持直接检查 OPC 容器或 XML 树。

| 层级 | 包名 | 职责 | 版本 |
| --- | --- | --- | --- |
| 总入口 | [`ooxml-inspector`](./packages/ooxml-inspector/README.zh-CN.md) | 顶层统一入口包（当前仅导出 `.xlsx`，`.docx` 与 `.pptx` 尚未支持） | `0.1.0` |
| 格式层 | [`@ooxml-inspector/xlsx`](./packages/xlsx/README.zh-CN.md) | Excel（`.xlsx` / `.xlsm` / `.xltx`）只读检查单入口（`openWorkbook`）：流式忠实 Part 模型（`WorkbookPart`、`SharedStringsPart`、`StylesPart`、`WorksheetPart`、`TablePart`、`CommentsPart`）+ `Workbook`/`Sheet` Facade 与 Part 级按需 `rawXml()` | `0.1.0` |
| 基础层 | [`@ooxml-inspector/opc`](./packages/opc/README.zh-CN.md) | 纯 ECMA-376 Part 2 OPC 容器：ZIP 解包、Part 路径、忠实 `[Content_Types].xml` 与 `*.rels` 模型及按需 `rawXml()` | `0.1.0` |
| 基础层 | [`@ooxml-inspector/xml`](./packages/xml/README.zh-CN.md) | 纯 W3C XML 1.0 + 命名空间流式游标（`readXml` / `XmlReader`）与按需文档树（`XmlDocument`、`XmlNode`），全仓库唯一 XML 读取底座 | `0.1.0` |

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
    // 读取忠实的工作表布局与单元格属性
    console.log(sheet.dimension?.ref);
    console.log(sheet.mergeCells.map((m) => m.ref));
    console.log(sheet.col(1)?.width, sheet.row(2)?.ht, sheet.row(2)?.customHeight);

    const cell = sheet.cell('C1');
    const val = sheet.cellValue('C1');
    console.log(cell?.cm, cell?.f, val?.valueType, val?.value);

    // 核对未建模区块或私有扩展时，按需访问 Part 级 rawXml() / rawPackage
    console.log('root:', sheet.rawXml().root.name);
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
- 模块设计：[xml.md](./docs/design/xml.md) · [opc.md](./docs/design/opc.md) · [xlsx/README.md](./docs/design/xlsx/README.md) · [xlsx/styles.md](./docs/design/xlsx/styles.md)
- OOXML 规范调研与 Excel 实测档案：`docs/research/`
- 开发与协作指引：[AGENTS.md](./AGENTS.md)

## 许可

[MIT](./LICENSE)
