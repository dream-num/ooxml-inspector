# @ooxml-inspector/xlsx

[English](./README.md) | 中文

纯 TypeScript 实现的只读 SpreadsheetML（`.xlsx` / `.xlsm` / `.xltx`）检查库。

`@ooxml-inspector/xlsx` 在内部组合 `@ooxml-inspector/opc` 与 `@ooxml-inspector/xml`，提供单入口工作簿读取器（`openWorkbook`），按两层组织：
- **Layer 1（Part 忠实模型）**：通过流式游标直出 `workbook.xml`、`sharedStrings.xml`、`styles.xml`、`worksheets/sheet*.xml`、`tables/table*.xml` 与 `comments*.xml` 的 1:1 忠实纯数据模型（省略的可选属性严格保留 `undefined`），并在 Part 级提供按需懒解析缓存的 `rawXml()`。
- **Layer 2（高层只读 Facade）**：提供 `Workbook`、`Sheet` 与 `resolveCellValue()`，基于内存中的 Part 模型完成稀疏坐标查找与跨 Part 语义值读取。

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
    // 忠实的 OOXML 单元格原始属性（t、s、cm、vm、v、f、is）
    const cell = sheet.cell('C1');
    console.log(cell?.ref, cell?.t, cell?.s, cell?.cm, cell?.f);

    // 跨 Part 语义值解析（共享字符串解引用、数值/布尔、缓存空串区分）
    const val = sheet.cellValue('C1');
    console.log(val?.valueType, val?.value, val?.hasCachedValue);

    // 未建模区块或私有扩展按需通过 Part 级 rawXml() 检查
    console.log(sheet.rawXml().root.name);
}
```

## 公开 API

- `openWorkbook(bytes, options?)` / `Workbook.open(bytes, options?)`：同步打开 `.xlsx` / `.xlsm` / `.xltx` 归档（`OpenWorkbookOptions`，含默认 200 MiB 的 `maxUncompressedBytes`）。
- `Workbook`（Facade）：
  - `date1904`、`rawPackage`、`rawPart`、`part`（`WorkbookPart`）、按需懒解析缓存的 `rawXml()`。
  - `sheets()` / `sheet(name)` / `sheetAt(index)`：按 `<sheets>` 文档顺序访问普通工作表（过滤 chartsheet 等非普通表；`wb.part.sheets` 保留全部原始声明）。
  - `sharedStringsPart()` / `sharedStrings()`：按需流式解析 `SharedStringsPart` 与解码后的字符串列表（`ST_Xstring` 单趟解码，自动排除 `<rPh>` 拼音节点）。
  - `stylesPart()`：按需流式解析 `StylesPart`，涵盖 `numFmts`、`fonts`、`fills`、`borders`、`cellStyleXfs`、`cellXfs`、`cellStyles`、`dxfs`、`tableStyles` 与 `colors`。
- `Sheet`（Facade）：
  - `name`、`sheetId`、`state`（`SheetState`：`'visible' | 'hidden' | 'veryHidden'`）、`path`、`rawPart`、`part`（`WorksheetPart`）、按需懒解析缓存的 `rawXml()`。
  - `dimension`、`sheetFormatPr`、`cols`、`rows`、`mergeCells`（完整的 `sheetPr`、`sheetViews`、`sheetProtection`、`autoFilter`、`conditionalFormattings`、`dataValidations`、`hyperlinks`、`pageMargins`、`pageSetup`、`headerFooter`、`tableParts` 可经 `sheet.part` 直接访问）。
  - `tableParts()` / `commentsPart()`：按工作表关系按需流式解析 `TablePart[]` 与可选 `CommentsPart`。
  - `col(colIndex)` / `row(rowNumber)` / `cell(ref)` / `cellAt(row, col)` / `forEachCell(fn)`：零分配访问忠实 `Col`、`Row` 与 `Cell` 数据。
  - `cellValue(ref)` / `cellValueAt(row, col)` 与 `resolveCellValue(cell, sharedStrings?, partPath?)`：解析语义 `ResolvedCellValue`（`value: CellValue`、`valueType: CellValueType`、`hasCachedValue`）。
- Part 忠实模型：`XmlPartModel`、`WorkbookPart`（`WorkbookPr`、`WorkbookView`、`WorkbookSheetRef`、`DefinedName`、`CalcPr`）、`SharedStringsPart`、`StylesPart`（`NumFmt`、`Font`、`Fill`、`Border`、`Xf`、`CellStyle`、`Dxf`、`TableStyles`、`StyleColor`、`StyleColors`）、`WorksheetPart`（`SheetPr`、`SheetDimension`、`SheetView`、`SheetFormatPr`、`Col`、`Row`、`Cell`、`CellFormula`、`SheetProtection`、`AutoFilter`、`MergeCell`、`ConditionalFormatting`、`DataValidations`、`Hyperlink`、`PageMargins`、`PageSetup`、`HeaderFooter`、`TablePartRef`）、`TablePart`（`TableColumn`、`TableStyleInfo`）与 `CommentsPart`（`SheetComment`）。
- `XlsxError`、`XlsxErrorCode`、`XlsxErrorOptions`：面对缺失或非法工作簿、工作表、共享字符串、样式、表格、批注、单元格坐标或单元格值结构时抛出的类型化错误。

## 许可

MIT
