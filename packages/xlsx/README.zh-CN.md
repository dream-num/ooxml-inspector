# @ooxml-inspector/xlsx

[English](./README.md) | 中文

纯 TypeScript 实现的只读 SpreadsheetML（`.xlsx` / `.xlsm` / `.xltx`）检查库，既提供高层语义查询，又无损保留底层 OOXML 细节；内部组合 `@ooxml-inspector/opc`、`@ooxml-inspector/xml` 与 `@ooxml-inspector/drawingml`，提供单入口 `openWorkbook`。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（ESM，纯 TypeScript/JavaScript，无原生绑定）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add @ooxml-inspector/xlsx
```

## 快速开始

```ts
import { openWorkbook } from '@ooxml-inspector/xlsx';

const wb = openWorkbook(bytes);
const sheet = wb.sheet('Sheet1');

if (sheet) {
    // 1. Facade：查单元格、语义值与行列
    const cell = sheet.cell('C1');
    const val = sheet.cellValue('C1');
    console.log(cell?.ref, cell?.f?.text, val?.valueType, val?.value);

    // 2. Part Model：Facade 未覆盖或核对原始 OOXML 属性
    const frozenPane = sheet.part.sheetViews[0]?.pane;
    const xf = cell?.s !== undefined ? wb.stylesPart()?.cellXfs[cell.s] : undefined;
    console.log(frozenPane?.state, xf?.numFmtId);

    // 3. XML Tree 与 OPC：检查未建模区块、<extLst> 私有扩展或任意 Part
    console.log(sheet.xmlDocument().findFirst('extLst')?.rawStr());
    console.log(wb.rawPackage.part('/xl/pivotTables/pivotTable1.xml')?.path);
}
```

## 三层检查视图（Facade → Part Model → XML Tree）

按当前检查任务的粒度选择视图：常见查询直接用 **Facade**，需要核对原始 OOXML 属性时下钻 **Part Model**，检查未建模特性或私有扩展时按需展开 **XML Tree**（配合底层 OPC `Package`）。

| 视图 | 适用场景 | 入口与特性 |
| --- | --- | --- |
| **Facade**（高层语义） | 查工作表、单元格值、行列、合并区域 | `Workbook`、`Sheet`、`resolveCellValue()`；稀疏坐标查找与跨 Part 语义值解析（共享字符串解引用、数值/布尔、缓存空串区分） |
| **Part Model**（OOXML 忠实模型） | Facade 未封装，或需核对原始 OOXML 属性（样式、主题、绘图、图表、富文本 runs、冻结窗格、筛选、条件格式、数据验证、表格、批注、线程批注、metadata、calcChain、文档属性、外部链接、图表页签等） | `wb.part`、`sheet.part`、`wb.stylesPart()`、`wb.sharedStringsPart()`、`wb.themePart()`、`wb.metadataPart()`、`wb.calcChainPart()`、`wb.coreProperties()`、`wb.extendedPropertiesPart()`、`wb.customPropertiesPart()`、`wb.externalLinkParts()`、`wb.chartsheetParts()`、`wb.chartsheetDrawingPart(cs)`、`wb.drawingChartParts(drawing)`、`wb.personsPart()`、`sheet.tableParts()`、`sheet.commentsPart()`、`sheet.threadedCommentsPart()`、`sheet.drawingPart()`、`sheet.chartParts()`；流式直出纯数据对象，1:1 对齐 OOXML 命名，省略属性保持 `undefined` |
| **XML Tree**（按需只读树） | 检查未建模特性、`<extLst>` 扩展或包内其他 Part | `xmlDocument()` 按需懒解析并缓存命名空间感知的 `XmlDocument` / `XmlNode`；`wb.rawPackage` 直接访问整包任意条目与 `.rels` |

## API 概览

### 打开工作簿

- `openWorkbook(bytes, options?)` / `Workbook.open(bytes, options?)`：同步打开 `.xlsx` / `.xlsm` / `.xltx` 字节流。`OpenWorkbookOptions.maxUncompressedBytes` 默认 200 MiB。

### Facade（常规查询）

- **`Workbook`**
  - 工作表访问：`sheets()`、`sheet(name)`、`sheetAt(index)`。按 `<sheets>` 文档顺序返回普通工作表（过滤 chartsheet 等非普通表；`wb.part.sheets` 保留全部原始声明）。
  - 常用属性与跨 Part 辅助：`date1904`、`sharedStrings()`（解码后的共享字符串数组，单趟 `ST_Xstring` 解码并排除 `<rPh>` 拼音节点）。
  - 下钻入口：`part`（`WorkbookPart`）、`sharedStringsPart()`、`stylesPart()`、`themePart()`、`metadataPart()`、`calcChainPart()`、`coreProperties()`、`extendedPropertiesPart()`、`customPropertiesPart()`、`externalLinkParts()`、`chartsheetParts()`、`chartsheetDrawingPart(cs)`、`drawingChartParts(drawing)`、`personsPart()`、`xmlDocument()`、`rawPart`、`rawPackage`。
- **`Sheet`**
  - 基本信息与高频只读视图：`name`、`sheetId`、`state`、`path`、`dimension`、`sheetFormatPr`、`cols`、`rows`、`mergeCells`。
  - 单元格与行列查询：`col(colIndex)`、`row(rowNumber)`、`cell(ref)`、`cellAt(row, col)`、`forEachCell(fn)`。
  - 语义值读取：`cellValue(ref)`、`cellValueAt(row, col)`，返回 `ResolvedCellValue`（`value`、`valueType`、`hasCachedValue`）。
  - 下钻入口：`part`（`WorksheetPart`）、`tableParts()`、`commentsPart()`、`threadedCommentsPart()`、`drawingPart()`、`chartParts()`、`xmlDocument()`、`rawPart`。
- **`resolveCellValue(cell, sharedStrings?, partPath?)`**：脱离 `Sheet` 单独解析任意 `Cell` 的语义值。
- **`richTextToPlainText(richText)`**：从单个 `RichText`（`sharedStringsPart().si[index]`、`cell.is` 或 `commentsPart().commentList[index].text`）提取纯文本（排除 `<rPh>` 东亚注音）。
- **`drawingTextBodyToPlainText(textBody)`**：从 DrawingML `DrawingTextBody`（`DrawingPart` 中的形状文本 `sp.txBody`，或 `ChartPart` 中收窄 `ChartTitle.tx?.type === 'rich'` 后的 `tx.rich`）提取纯文本。

### Part Model（OOXML 忠实模型）

所有 Part 模型均继承 `XmlPartModel`（含 `path`、`rawPart` 与按需懒解析缓存的 `xmlDocument()`），未按需访问的关联 Part 不会提前解析：

| OOXML Part | 访问入口 | 模型类型 |
| --- | --- | --- |
| `xl/workbook.xml` | `wb.part` | `WorkbookPart` |
| `xl/sharedStrings.xml` | `wb.sharedStringsPart()` | `SharedStringsPart` |
| `xl/styles.xml` | `wb.stylesPart()` | `StylesPart` |
| `xl/worksheets/sheet*.xml` | `sheet.part` | `WorksheetPart` |
| `xl/tables/table*.xml` | `sheet.tableParts()` | `TablePart` |
| `xl/comments*.xml` | `sheet.commentsPart()` | `CommentsPart` |
| `xl/metadata.xml` | `wb.metadataPart()` | `MetadataPart` |
| `xl/calcChain.xml` | `wb.calcChainPart()` | `CalcChainPart` |
| `docProps/core.xml` | `wb.coreProperties()` | `CoreProperties` |
| `docProps/app.xml` | `wb.extendedPropertiesPart()` | `ExtendedPropertiesPart` |
| `docProps/custom.xml` | `wb.customPropertiesPart()` | `CustomPropertiesPart` |
| `xl/externalLinks/externalLink*.xml` | `wb.externalLinkParts()` | `ExternalLinkPart` |
| `xl/chartsheets/sheet*.xml` | `wb.chartsheetParts()` | `ChartsheetPart` |
| `xl/threadedComments/threadedComment*.xml` | `sheet.threadedCommentsPart()` | `ThreadedCommentsPart` |
| `xl/persons/person.xml` | `wb.personsPart()` | `PersonsPart` |
| `xl/theme/theme*.xml` | `wb.themePart()` | `ThemePart` |
| `xl/drawings/drawing*.xml` | `sheet.drawingPart()`、`wb.chartsheetDrawingPart(cs)` | `DrawingPart` |
| `xl/charts/chart*.xml` | `sheet.chartParts()`、`wb.drawingChartParts(drawing)` | `ChartPart` |

各 Part 内部的子元素结构与枚举类型均按 ECMA-376（线程批注与人员目录按 `[MS-XLSX]`）原始标签/属性命名并从本包导出，具体字段以 TypeScript 类型定义（`.d.ts`）和 IDE 自动补全为准。

### 错误处理

- `XlsxError`（附带 `code: XlsxErrorCode` 与可选 `path`/`cellRef`）：遇到缺失或非法的工作簿、工作表、图表工作表、绘图（含 `sheet.drawingPart()` / `wb.chartsheetDrawingPart(cs)` 内部遇到的形状/文本/填充校验错误，包装为 `INVALID_DRAWING` 并通过 `cause` 保留原始 `DrawingMlError`）、共享字符串、样式、表格、批注、线程批注、人员目录、元数据、计算链、扩展/自定义属性、外部链接或单元格结构时抛出。
- `DrawingMlError`（重导出自 `@ooxml-inspector/drawingml`，附带 `code: 'INVALID_THEME' | 'INVALID_DRAWING' | 'INVALID_CHART'`）：由 `wb.themePart()`（`INVALID_THEME`）及 `sheet.chartParts()` / `wb.drawingChartParts(drawing)`（`INVALID_CHART`）在遇到非法主题或图表结构时直接抛出（`docProps/core.xml` 错误由 `@ooxml-inspector/opc` 抛出 `OpcError`；XML 语法错误由 `@ooxml-inspector/xml` 抛出 `XmlError`）。

## 许可

MIT
