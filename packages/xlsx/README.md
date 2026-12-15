# @ooxml-inspector/xlsx

English | [中文](./README.zh-CN.md)

Read-only SpreadsheetML (`.xlsx` / `.xlsm` / `.xltx`) inspector in pure TypeScript.

`@ooxml-inspector/xlsx` provides a single-entry workbook reader (`openWorkbook`) that internally composes `@ooxml-inspector/opc` and `@ooxml-inspector/xml`. It exposes parsed spreadsheet domain semantics (`Workbook`, `Sheet`, sparse `Cell`, `CellFormula`, shared strings) alongside lossless `rawXml` access to the underlying `XmlDocument` and `XmlNode` trees, supporting both Transitional and Strict OOXML.

## Runtime & Dependencies

- **Runtimes**: Node.js 20+, Bun, and modern browsers (ESM, pure TypeScript/JavaScript, no native bindings).
- **Peer dependencies**: None.

## Installation

```bash
pnpm add @ooxml-inspector/xlsx
```

## Quick Start

```ts
import { openWorkbook } from '@ooxml-inspector/xlsx';

const wb = openWorkbook(bytes);

console.log('date1904:', wb.date1904);
console.log('sheets:', wb.sheets().map((s) => `${s.name} (${s.state})`));

const sheet = wb.sheet('Sheet1');
const cell = sheet?.cell('C1');
if (cell) {
    // Parsed spreadsheet semantics
    console.log(cell.ref, cell.valueType, cell.value, cell.formula);

    // Lossless access to underlying <c> XML attributes and child nodes
    console.log('cm:', cell.rawXml.attr('cm'));
}
```

## Public API

- `openWorkbook(bytes, options?)` / `Workbook.open(bytes, options?)`: Synchronously opens a `.xlsx` / `.xlsm` / `.xltx` archive (`OpenWorkbookOptions`, including `maxUncompressedBytes`, defaulting to 200 MiB).
- `Workbook`:
  - `date1904`: Whether the workbook uses the 1904 date system (`<workbookPr date1904="1"/>`).
  - `sheets()` / `sheet(name)` / `sheetAt(index)`: Access worksheets in `<sheets>` document order (non-worksheet tabs such as chartsheets are excluded).
  - `sharedStrings()`: Decoded shared string table (`ST_Xstring` single-pass unescaping, excluding `<rPh>` phonetic runs; empty array if `sharedStrings.xml` is absent).
  - `rawPackage`: Underlying `@ooxml-inspector/opc` `Package`.
  - `rawXml`: Underlying `workbook.xml` `XmlDocument`.
- `Sheet`:
  - `name`, `sheetId`, `state` (`SheetState`: `'visible' | 'hidden' | 'veryHidden'`), `path`, `rawPart`, `rawXml` (worksheet `XmlDocument`)
  - `dimension`: Declared `<dimension>` (`SheetDimension | undefined`, extending `CellRange` with `rawXml`).
  - `sheetFormatPr`: Worksheet default layout properties (`SheetFormatPr | undefined`: `baseColWidth`, `defaultColWidth`, `defaultRowHeight`, `customHeight`, `zeroHeight`, `outlineLevelRow`, `outlineLevelCol`, `thickTop`, `thickBottom`, `rawXml`).
  - `cols` / `col(colIndex)`: Column range definitions (`readonly Col[]` across all `<cols>` blocks; 1-based lookup via `col(colIndex)`).
  - `rows` / `row(rowNumber)`: Sparse rows map (`ReadonlyMap<number, Row>`, keyed by 1-based row number in document order, including cell-less rows carrying height/hidden/style/outline properties; each `Row` exposes `cells: ReadonlyMap<number, Cell>` keyed by 1-based column).
  - `mergeCells`: Merged cell ranges in document order (`readonly MergeCell[]`, each extending `CellRange` with `rawXml`).
  - `cell(ref)` / `cellAt(row, col)`: Lookup a sparse cell by A1 reference (column letters are ASCII case-insensitive) or 1-based `(row, col)`.
  - `forEachCell(fn)`: Zero-allocation traversal over all sparse cells in `<sheetData>` document order.
- `CellRange`: 1-based inclusive rectangular range (`ref`, `startRow`, `startCol`, `endRow`, `endCol`).
- `Cell`:
  - `ref`, `row`, `col` (1-based), `value` (`CellValue`), `valueType` (`CellValueType`: `'empty' | 'number' | 'string' | 'boolean' | 'error'`), `formula` (`CellFormula | undefined`), `styleIndex`, `rawXml` (`<c>` `XmlNode`).
- `CellFormula`:
  - `kind` (`FormulaKind`: `'normal' | 'shared' | 'array' | 'dataTable'`), `text` (`undefined` on shared-formula slave cells that omit text), `ref`, `sharedIndex`, `hasCachedValue` (distinguishes uncached formulas from cached empty strings `<v/>`), `rawXml` (`<f>` `XmlNode`).
- `XlsxError`, `XlsxErrorCode`, `XlsxErrorOptions`: Typed errors thrown on missing or invalid workbook, worksheet, shared strings, cell reference, or cell value structures.

## License

MIT
