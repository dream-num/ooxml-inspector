# ooxml-inspector

[English](./README.md) | 中文

面向程序化读取、单元测试、评测系统与导出检查的纯 TypeScript 只读 OOXML 检查库，既提供高层语义查询，又无损保留底层 OOXML 细节，支持 SpreadsheetML（Excel，`.xlsx` / `.xlsm` / `.xltx`）、PresentationML（PowerPoint，`.pptx` / `.pptm` / `.potx`）与 WordprocessingML（Word，`.docx`）。

## 核心特点

- **三层渐进检查视图（Facade · Part Model · XML Tree）**：按检查粒度逐层下钻，兼顾易用性与协议级精度；未访问的关联 Part 不会提前解析。
- **纯只读，无副作用**：专注准确读取与检查，不承担文件写入、公式求值或排版渲染。
- **纯 TypeScript，无原生依赖**：仅依赖纯 JS 底层库（`saxes`、`fflate`），运行于 Node.js 20+、Bun 与现代浏览器。
- **按标准严格分层**：`@ooxml-inspector/xml` → `@ooxml-inspector/opc` → `@ooxml-inspector/drawingml` → `@ooxml-inspector/xlsx` / `@ooxml-inspector/pptx` / `@ooxml-inspector/docx`。解析规则依据 ECMA-376 和 Excel、PowerPoint、Word 实测档案。

## 快速开始

安装总入口包 `ooxml-inspector`（单一格式也可直接安装 `@ooxml-inspector/xlsx`、`@ooxml-inspector/pptx` 或 `@ooxml-inspector/docx`）：

```bash
pnpm add ooxml-inspector
```

### 三层检查视图（Facade → Part Model → XML Tree）

| 视图 | 适用场景 | 入口 |
| --- | --- | --- |
| **Facade**（`F*` 高层语义） | 常见语义查询、坐标样式、公式展开、MCE 折叠与跨 Part 解引用 | `FWorkbook` / `FWorksheet` / `FCell` / `FDrawingObject`；`FPresentation` / `FSlide` / `FSlideObject` / `FDocument` |
| **Part Model**（1:1 OOXML） | 核对原始 OOXML 属性、读取未封装特性或 `<extLst>` 强类型/未知扩展 | `wb.parts.*`、`ws.parts.*`、`pres.parts.*`、`slide.parts.*`、`doc.parts.*` 与元素级 `.partModel` |
| **XML Tree & OPC** | 检查未建模区块、原始 `<mc:AlternateContent>` 或包内任意 Part | `xmlDocument()`（Part 级按需缓存）、`rawPackage` |

### 检查 Excel（`.xlsx` / `.xlsm` / `.xltx`）

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const ws = wb.worksheet('Summary');

if (ws) {
    const cell = ws.cell('C2');
    console.log(cell.valueType, cell.value, cell.formula()?.text);
    console.log(cell.style()?.font?.name, cell.style()?.numFmt.formatCode);
    console.log(ws.drawingObjects().map((o) => o.kind));
    console.log(ws.xmlDocument().findFirst('extLst')?.rawStr());
}
```

### 检查 PowerPoint（`.pptx` / `.pptm` / `.potx`）

```ts
import { openPresentation } from 'ooxml-inspector';

const pres = openPresentation(bytes);

for (const slide of pres.slides()) {
    console.log(slide.slideNumber, slide.hidden, slide.objects().map((o) => o.kind));
    for (const shape of slide.shapes()) console.log(shape.name, shape.text());
    console.log(slide.parts.notesSlide()?.cSld.spTree.children);
    console.log(slide.parts.charts().length, slide.parts.chartExs().length);
}
```

### 检查 Word（`.docx`）

```ts
import { openDocument } from 'ooxml-inspector';

const doc = openDocument(bytes);
console.log(doc.text());

for (const block of doc.blocks()) {
    if (block.kind === 'paragraph') console.log(block.styleId, block.text());
}
console.log(doc.parts.styles()?.styles.length, doc.parts.comments()?.comments.length);
console.log(doc.parts.coreProperties()?.title);
```

详细用法、Part 一览表与错误处理，见 [`ooxml-inspector`](./packages/ooxml-inspector/README.zh-CN.md)、[`@ooxml-inspector/xlsx`](./packages/xlsx/README.zh-CN.md)、[`@ooxml-inspector/pptx`](./packages/pptx/README.zh-CN.md) 与 [`@ooxml-inspector/docx`](./packages/docx/README.zh-CN.md)。

## 与现有方案的差异

- **对比常规读写库（`openpyxl`、`SheetJS`、`exceljs`、`calamine` 等）**：读写库面向业务编辑，通常会丢弃底层 XML 细节（如 `cm`/`vm`、`f/@t` 与 `f/@ref`、缓存空串与未缓存公式的区分、`x14` 扩展、`<mc:AlternateContent>` 分支），遇到未支持特性往往只能退回手写 ZIP + XML。`ooxml-inspector` 在同一套体系内保留 **Part Model → `xmlDocument()` → `rawPackage`** 的完整无损检查路径。
- **对比手写 ZIP + 正则/通用 XML 解析**：无需手工处理命名空间前缀、Strict/Transitional 变体与相对 `.rels` 寻址。
- **对比 `.NET OpenXmlValidator`**：不依赖 .NET 运行时，可直接嵌入 TypeScript / Node 测试与评测流程。

## 包结构

| 层级 | 包名 | 职责 |
| --- | --- | --- |
| 总入口 | [`ooxml-inspector`](./packages/ooxml-inspector/README.zh-CN.md) | 顶层聚合入口（支持 `.xlsx`、`.pptx` 与 `.docx`） |
| 格式层 | [`@ooxml-inspector/xlsx`](./packages/xlsx/README.zh-CN.md) | Excel（`.xlsx` / `.xlsm` / `.xltx`）只读检查单入口（`openWorkbook`） |
| 格式层 | [`@ooxml-inspector/pptx`](./packages/pptx/README.zh-CN.md) | PowerPoint（`.pptx` / `.pptm` / `.potx`）只读检查单入口（`openPresentation`） |
| 格式层 | [`@ooxml-inspector/docx`](./packages/docx/README.zh-CN.md) | Word（`.docx`）只读检查单入口（`openDocument`） |
| 共享层（内部） | [`@ooxml-inspector/drawingml`](./packages/drawingml/README.zh-CN.md) | 供格式包复用的 DrawingML（`a:` / `c:` / `cs:` / `cx:` / `dgm:`）流式解析内部共享包 |
| 基础层 | [`@ooxml-inspector/formula`](./packages/formula/README.zh-CN.md) | 零运行时依赖的 SpreadsheetML 公式包（词法扫描、只读 AST、无损引用偏移） |
| 基础层 | [`@ooxml-inspector/opc`](./packages/opc/README.zh-CN.md) | 纯 ECMA-376 Part 2 OPC 容器（ZIP 解包、Part、`[Content_Types].xml`、`*.rels`、`core.xml`） |
| 基础层 | [`@ooxml-inspector/xml`](./packages/xml/README.zh-CN.md) | 纯 W3C XML 1.0 + 命名空间流式游标（`XmlReader`）与按需文档树（`XmlDocument`） |

## 本地开发与验证

```bash
pnpm install
pnpm check       # Biome 代码规范与格式检查
pnpm build       # 构建全部工作区子包
pnpm typecheck   # TypeScript 类型检查
pnpm test        # 单元测试与真机 Excel / PowerPoint 样张集成测试
```

## 文档索引

- 领域术语表：[CONTEXT.md](./CONTEXT.md)
- 整体架构与分层原则：[docs/design/architecture.md](./docs/design/architecture.md)
- 模块设计：[xml](./docs/design/xml.md) · [opc](./docs/design/opc.md) · [formula](./docs/design/formula.md) · [drawingml](./docs/design/drawingml/README.md) · [xlsx](./docs/design/xlsx/README.md) · [pptx](./docs/design/pptx/README.md) · [docx](./docs/design/docx/README.md)
- OOXML 规范调研与 Excel / PowerPoint / Word 实测档案：[docs/research/README.md](./docs/research/README.md)
- 开发与协作指引：[AGENTS.md](./AGENTS.md)

## 许可

[MIT](./LICENSE)
