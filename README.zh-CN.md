# ooxml-inspector

[English](./README.md) | 中文

面向程序化读取、单元测试、评测系统与导出检查的纯 TypeScript 只读 OOXML 检查库，既提供高层语义查询，又无损保留底层 OOXML 细节（支持 `.xlsx` 与 `.pptx` 演示文稿、幻灯片、备注页、版式、母版、主题与图表检查）。

## 核心特点

- **既提供高层语义，又无损保留底层细节（Facade · Part Model · XML Tree）**：按当前任务逐层下钻，兼顾易用性与协议级精度：
  - **Facade**：面向常见检查的高层语义视图（工作表、稀疏单元格查找、跨 Part 语义值解引用）。
  - **Part Model**：流式直出的 1:1 OOXML 忠实纯数据模型（原样保留规范标签/属性名与 `undefined` 省略状态，不折叠细节、不补全默认值）。
  - **XML Tree**：Part 级按需懒解析并缓存的命名空间感知只读 `XmlDocument` / `XmlNode`（`xmlDocument()`），配合 `wb.rawPackage` 直达包内任意 OPC Part，覆盖未建模区块、`<mc:AlternateContent>` 与子元素级扩展，平时零树开销。
- **纯只读，不做写入**：专注于准确读取与检查，不承担文件写入、公式求值或排版渲染，模型轻量且无副作用。
- **纯 TypeScript，无原生依赖**：仅依赖纯 JS 底层库（`saxes`、`fflate`），不依赖 .NET 或本地编译工具链，运行于 Node.js 20+、Bun 与现代浏览器。
- **按标准严格分层**：每个包对应单一规范边界（`@ooxml-inspector/xml` → `@ooxml-inspector/opc` → `@ooxml-inspector/drawingml` → `@ooxml-inspector/xlsx` / `@ooxml-inspector/pptx`），解析行为结合 ECMA-376 规范与真实 Microsoft Excel / PowerPoint 样张双重验证。

## 快速开始

安装总入口包 `ooxml-inspector`（若仅检查 `.xlsx`，也可直接安装 `@ooxml-inspector/xlsx`），无需手动组合底层 OPC 或 XML 包：

```bash
pnpm add ooxml-inspector
```

### 三层检查视图（Facade → Part Model → XML Tree）

| 视图 | 适用场景 | 入口与特性 |
| --- | --- | --- |
| **Facade**（`F*` 高层语义） | 查页签、普通工作表、图表工作表、激活页签、定义名称、样式、表格、区域矩阵、单元格值、公式、超链接、数据验证和条件格式（标准与 x14）、批注、绘图对象、行列、合并区域 | `FWorkbook`、`FWorksheet`、`FChartsheet`、`FSheet`、`FRange`、`FCell`、`FRow`、`FCol`、`FFormula`、`FDrawingObject`、`FDeclaredStyle`、`FStyle`、`FNamedStyle`、`FDifferentialStyle`、`FNumberFormat`、`FFont`、`FFill`、`FBorder`、`FAlignment`、`FProtection`、`FStyleColor`、`FHyperlink`、`FDataValidation`、`FConditionalFormatting`、`FConditionalFormattingRule`、`FComment`、`FThreadedComment`；大小写不敏感查找、稀疏坐标定位、MCE 分支展开与跨 Part 语义解引用 |
| **Part Model**（OOXML 忠实模型） | Facade 未封装、核对原始 OOXML 属性（样式、主题、绘图、图表、富文本 runs、冻结窗格、筛选、条件格式、表格、批注、线程批注、metadata、calcChain、文档属性、外部链接、图表页签等），或读取 Part 级 `extLst` 扩展 | `wb.parts.*`、`ws.parts.*`、`cs.parts.*` 及元素级 `.partModel`；1:1 对齐 OOXML 命名，省略属性保持 `undefined`，Part 级 `extLst` 提供强类型分支与 `XmlNode` 无损回退 |
| **XML Tree**（按需只读树） | 检查未建模区块、`<mc:AlternateContent>`、子元素级扩展或包内任意 Part | `xmlDocument()` 按需返回缓存的 `XmlDocument` / `XmlNode`；`wb.rawPackage` 直达底层 OPC 容器 |

### 1. Facade：检查单元格、公式与布局

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(exportedBytes);
const ws = wb.worksheet('Summary');

if (ws) {
    const cell = ws.cell('C2');
    console.log(cell.valueType, cell.value, cell.formula()?.text, cell.hyperlink()?.target, cell.comment()?.text);

    console.log(
        cell.style()?.font?.name,
        cell.style()?.numFmt.formatCode,
        cell.style()?.namedStyle?.name,
        cell.declaredStyle()?.index,
        ws.row(2).declaredStyle()?.index,
        ws.col('C').declaredStyle()?.index,
    );
    console.log(ws.dimension()?.ref, ws.usedRange()?.ref);
    console.log(ws.col('A').width, ws.row(2).height, ws.mergedRanges().map((m) => m.ref));
    console.log(ws.range('A1:C3').values());
}

// 工作簿级查找（名称大小写不敏感）
console.log(wb.tabs.map((t) => [t.tabIndex, t.kind, t.name]));
console.log(wb.activeSheet()?.name, wb.definedName('TaxRate')?.text, wb.table('SalesTable')?.table.ref);
```

### 2. Part Model：检查样式、工作表特性、表格与批注

```ts
import { openWorkbook } from 'ooxml-inspector';
import { richTextToPlainText } from 'ooxml-inspector/xlsx';

const wb = openWorkbook(exportedBytes);
const ws = wb.worksheet('Summary');

if (ws) {
    // 样式表通过 wb.parts 按需加载：用 cell.partModel.s 定位 cellXfs 与字体
    const styles = wb.parts.styles();
    const s = ws.cell('A1').partModel?.s;
    const xf = s !== undefined ? styles?.cellXfs[s] : undefined;
    const font = xf?.fontId !== undefined ? styles?.fonts[xf.fontId] : undefined;
    console.log(xf?.numFmtId, font?.name, font?.sz, font?.b);

    // 冻结窗格、自动筛选、表格与批注（经 ws.parts 访问 1:1 Part Model）
    console.log(ws.parts.worksheet.sheetViews[0]?.pane?.state, ws.parts.worksheet.autoFilter?.ref);
    console.log(ws.parts.tables().map((t) => [t.displayName, t.ref]));
    console.log(
        ws.parts.comments()?.commentList.map((c) => [c.ref, richTextToPlainText(c.text)]),
    );
}

console.log(wb.parts.workbook.definedNames.map((dn) => [dn.name, dn.text]));
```

### 3. XML Tree 与 OPC：检查未建模区块、私有扩展与任意 Part

```ts
import { openWorkbook } from 'ooxml-inspector';
import { XlsxError } from 'ooxml-inspector/xlsx';

try {
    const wb = openWorkbook(exportedBytes);
    const ws = wb.worksheet('Summary');

    // Part 级按需解析 XmlDocument
    console.log(ws?.xmlDocument().findFirst('extLst')?.rawStr());

    // 整包任意 Part 直达
    console.log(wb.rawPackage.part('/customXml/item1.xml')?.contentType);
} catch (err) {
    if (err instanceof XlsxError) {
        console.error(err.code, err.path, err.message);
    }
}
```

完整导出说明与 API 概览见 [`ooxml-inspector`](./packages/ooxml-inspector/README.zh-CN.md)、[`@ooxml-inspector/xlsx`](./packages/xlsx/README.zh-CN.md) 与 [`@ooxml-inspector/pptx`](./packages/pptx/README.zh-CN.md)。

## 与现有方案的差异

- **对比常规读写库（`openpyxl`、`SheetJS`、`exceljs`、`calamine` 等）**：
  - 这类库面向业务取数与编辑，通常会丢弃或折叠底层 XML 细节（如单元格 `cm`/`vm`、`f/@t` 与 `f/@ref`、缓存空字符串 `<v/>` 与未缓存公式的区分、`row/@customHeight`、`x14` 扩展、`<mc:AlternateContent>` 分支）。
  - 对于读写库**尚未支持的特性或扩展**（如数据透视表、迷你图、自定义 `extLst`），其 API 无法检查，测试脚本往往只能退回手写 ZIP + XML 解析。`ooxml-inspector` 通过 **Part Model** 配合按需 **XML Tree（`xmlDocument()`）** 与 `wb.rawPackage`，在同一套体系内保留完整的底层检查路径。
- **对比手写 ZIP 解包加正则或通用 XML 解析**：容易受属性顺序、命名空间前缀、Strict/Transitional 变体和相对 `.rels` 路径影响，维护成本高。
- **对比 `.NET OpenXmlValidator`**：强绑定 .NET 生态，难以直接嵌入 TypeScript/Node 的单测与评测流程。

## 包结构

可直接安装总入口 `ooxml-inspector`，或单独安装 `@ooxml-inspector/xlsx` / `@ooxml-inspector/pptx`；底层基础包也独立发布，支持直接检查 OPC 容器、XML 或 SpreadsheetML 公式。

| 层级 | 包名 | 职责 |
| --- | --- | --- |
| 总入口 | [`ooxml-inspector`](./packages/ooxml-inspector/README.zh-CN.md) | 顶层统一入口包（当前支持 `.xlsx` 与 `.pptx`，`.docx` 尚未支持） |
| 格式层 | [`@ooxml-inspector/xlsx`](./packages/xlsx/README.zh-CN.md) | Excel（`.xlsx` / `.xlsm` / `.xltx`）只读检查单入口（`openWorkbook`），提供 Facade、流式 Part Model 与 Part 级按需 XML Tree |
| 格式层 | [`@ooxml-inspector/pptx`](./packages/pptx/README.zh-CN.md) | PowerPoint（`.pptx` / `.pptm` / `.potx`）只读检查单入口（`openPresentation`，`FPresentation`、`FSlide`、`FSlideObject`、`NotesSlidePart`、`NotesMasterPart`、`HandoutMasterPart`、`SlideLayoutPart`、`SlideMasterPart`、`ThemePart`、`slide.parts.charts()` 与 `slide.parts.chartExs()`），提供 Facade、流式 Part Model 与 Part 级按需 XML Tree |
| 共享层（内部） | [`@ooxml-inspector/drawingml`](./packages/drawingml/README.zh-CN.md) | 供格式包复用的 DrawingML（`a:` 主题/颜色/形状/文本框 + `c:` 图表 + `cs:` 图表样式/配色 + `cx:` ChartEx）流式解析内部共享包 |
| 基础层 | [`@ooxml-inspector/formula`](./packages/formula/README.zh-CN.md) | 零运行时依赖的 SpreadsheetML 公式包：无损 A1 词法扫描（`tokenizeFormula`）、只读 AST 解析（`parseFormula`）与无损引用偏移（`shiftFormula`） |
| 基础层 | [`@ooxml-inspector/opc`](./packages/opc/README.zh-CN.md) | 纯 ECMA-376 Part 2 OPC 容器：ZIP 解包、Part 路径、忠实 `[Content_Types].xml`、`*.rels` 与 `docProps/core.xml` 模型及按需 `xmlDocument()` |
| 基础层 | [`@ooxml-inspector/xml`](./packages/xml/README.zh-CN.md) | 纯 W3C XML 1.0 + 命名空间流式游标（`readXml` / `XmlReader`）与按需文档树（`XmlDocument`、`XmlNode`） |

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
- 模块设计：[xml.md](./docs/design/xml.md) · [opc.md](./docs/design/opc.md) · [formula.md](./docs/design/formula.md) · [drawingml.md](./docs/design/drawingml.md) · [xlsx/README.md](./docs/design/xlsx/README.md) · [xlsx/facade.md](./docs/design/xlsx/facade.md) · [xlsx/formulas.md](./docs/design/xlsx/formulas.md) · [xlsx/drawing.md](./docs/design/xlsx/drawing.md) · [xlsx/styles.md](./docs/design/xlsx/styles.md) · [pptx/README.md](./docs/design/pptx/README.md) · [pptx/facade.md](./docs/design/pptx/facade.md)
- OOXML 规范调研与 Excel 实测档案：`docs/research/`
- 开发与协作指引：[AGENTS.md](./AGENTS.md)

## 许可

[MIT](./LICENSE)
