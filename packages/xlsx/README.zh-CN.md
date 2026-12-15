# @ooxml-inspector/xlsx

[English](./README.md) | 中文

纯 TypeScript 实现的只读 SpreadsheetML（`.xlsx` / `.xlsm` / `.xltx`）检查库。

`@ooxml-inspector/xlsx` 提供单入口工作簿读取能力（`openWorkbook`），内部自动组合 `@ooxml-inspector/opc` 与 `@ooxml-inspector/xml`。对外同时暴露解析后的电子表格领域语义（`Workbook`、`Sheet`、稀疏 `Cell`、`CellFormula`、共享字符串）与无损的 `rawXml`（底层 `XmlDocument` / `XmlNode`），兼容 Transitional 与 Strict OOXML。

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

console.log('date1904:', wb.date1904);
console.log('sheets:', wb.sheets().map((s) => `${s.name} (${s.state})`));

const sheet = wb.sheet('Sheet1');
const cell = sheet?.cell('C1');
if (cell) {
    // 解析后的电子表格领域语义
    console.log(cell.ref, cell.valueType, cell.value, cell.formula);

    // 无损访问底层 <c> 元素的任意原始 XML 属性与子节点
    console.log('cm:', cell.rawXml.attr('cm'));
}
```

## 公开 API

- `openWorkbook(bytes, options?)` / `Workbook.open(bytes, options?)`：同步打开 `.xlsx` / `.xlsm` / `.xltx` 字节流（`OpenWorkbookOptions`，其中 `maxUncompressedBytes` 默认 200 MiB）。
- `Workbook`：
  - `date1904`：是否采用 1904 日期基准（`<workbookPr date1904="1"/>`）。
  - `sheets()` / `sheet(name)` / `sheetAt(index)`：按 `<sheets>` 文档顺序获取普通工作表（自动跳过图表工作表等非 worksheet 条目）。
  - `sharedStrings()`：解码后的共享字符串数组（执行 `ST_Xstring` 单遍反转义并忽略 `<rPh>` 注音节点；不含 `sharedStrings.xml` 时返回空数组）。
  - `rawPackage`：底层 `@ooxml-inspector/opc` `Package`。
  - `rawXml`：底层 `workbook.xml` `XmlDocument`。
- `Sheet`：
  - `name`、`sheetId`、`state`（`SheetState`：`'visible' | 'hidden' | 'veryHidden'`）、`path`、`rawPart`、`rawXml`（工作表 `XmlDocument`）
  - `dimension`：工作表声明的使用范围（`SheetDimension | undefined`，扩展 `CellRange` 并附带 `rawXml`）。
  - `sheetFormatPr`：工作表全局默认布局属性（`SheetFormatPr | undefined`：`baseColWidth`、`defaultColWidth`、`defaultRowHeight`、`customHeight`、`zeroHeight`、`outlineLevelRow`、`outlineLevelCol`、`thickTop`、`thickBottom`、`rawXml`）。
  - `cols` / `col(colIndex)`：工作表列定义列表（汇总全部 `<cols>` 块内的 `readonly Col[]`，支持按 1-based 列号查找）。
  - `rows` / `row(rowNumber)`：稀疏行映射（`ReadonlyMap<number, Row>`，按 1-based 行号索引并保留文档顺序，含无单元格的纯行属性空行；每行内通过 `cells: ReadonlyMap<number, Cell>` 按 1-based 列号索引单元格）。
  - `mergeCells`：按文档顺序排列的合并单元格列表（`readonly MergeCell[]`，每项扩展 `CellRange` 并附带 `rawXml`）。
  - `cell(ref)` / `cellAt(row, col)`：按 A1 坐标（列字母 ASCII 大小写不敏感）或 1-based `(row, col)` 查找单个稀疏单元格。
  - `forEachCell(fn)`：按 `<sheetData>` 文档顺序零分配遍历全部稀疏单元格。
- `CellRange`：1-based 闭区间矩形区域（`ref`、`startRow`、`startCol`、`endRow`、`endCol`）。
- `Cell`：
  - `ref`、`row`、`col`（1-based）、`value`（`CellValue`）、`valueType`（`CellValueType`：`'empty' | 'number' | 'string' | 'boolean' | 'error'`）、`formula`（`CellFormula | undefined`）、`styleIndex`、`rawXml`（`<c>` `XmlNode`）。
- `CellFormula`：
  - `kind`（`FormulaKind`：`'normal' | 'shared' | 'array' | 'dataTable'`）、`text`（共享公式从属格省略文本时为 `undefined`）、`ref`、`sharedIndex`、`hasCachedValue`（区分未缓存公式与缓存空字符串 `<v/>`）、`rawXml`（`<f>` `XmlNode`）。
- `XlsxError`、`XlsxErrorCode`、`XlsxErrorOptions`：缺失或非法工作簿、工作表、共享字符串、单元格坐标或单元格值结构时抛出的类型化错误。

## 许可

MIT
