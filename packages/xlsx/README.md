# @ooxml-inspector/xlsx

English | [中文](./README.zh-CN.md)

Read-only SpreadsheetML (`.xlsx` / `.xlsm` / `.xltx`) inspector in pure TypeScript.

`@ooxml-inspector/xlsx` composes `@ooxml-inspector/opc` and `@ooxml-inspector/xml` into a single-entry workbook reader (`openWorkbook`) split into two layers:
- **Layer 1 (Faithful Part models)**: Streaming zero-tree parsers for `workbook.xml`, `sharedStrings.xml`, and `worksheets/sheet*.xml` that preserve raw OOXML attributes (omitted optional attributes remain `undefined`) with lazy cached Part-level `rawXml()`.
- **Layer 2 (Read-only Facade)**: `Workbook`, `Sheet`, and `resolveCellValue()` for sparse lookup and cross-part semantic reading over the in-memory Part models.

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
const sheet = wb.sheet('Sheet1');

if (sheet) {
    // Faithful OOXML cell attributes (t, s, cm, vm, v, f, is)
    const cell = sheet.cell('C1');
    console.log(cell?.ref, cell?.t, cell?.s, cell?.cm, cell?.f);

    // Cross-part semantic value resolution (shared strings, numeric/bool, cached empty strings)
    const val = sheet.cellValue('C1');
    console.log(val?.valueType, val?.value, val?.hasCachedValue);

    // Lazy Part-level XmlDocument escape hatch for unmodeled blocks or extensions
    console.log(sheet.rawXml().root.name);
}
```

## Public API

- `openWorkbook(bytes, options?)` / `Workbook.open(bytes, options?)`: Synchronously opens a `.xlsx` / `.xlsm` / `.xltx` archive (`OpenWorkbookOptions`, including `maxUncompressedBytes`, defaulting to 200 MiB).
- `Workbook` (Facade):
  - `date1904`, `rawPackage`, `rawPart`, `part` (`WorkbookPart`), lazy cached `rawXml()`.
  - `sheets()` / `sheet(name)` / `sheetAt(index)`: Access worksheets in `<sheets>` document order (non-worksheet tabs such as chartsheets are filtered out, while `wb.part.sheets` preserves all declared entries).
  - `sharedStringsPart()` / `sharedStrings()`: Lazily streamed `SharedStringsPart` and decoded string list (`ST_Xstring` single-pass unescaping, excluding `<rPh>` phonetic runs).
- `Sheet` (Facade):
  - `name`, `sheetId`, `state` (`SheetState`: `'visible' | 'hidden' | 'veryHidden'`), `path`, `rawPart`, `part` (`WorksheetPart`), lazy cached `rawXml()`.
  - `dimension`, `sheetFormatPr`, `cols`, `rows`, `mergeCells`.
  - `col(colIndex)` / `row(rowNumber)` / `cell(ref)` / `cellAt(row, col)` / `forEachCell(fn)`: Zero-allocation access to faithful `Col`, `Row`, and `Cell` records.
  - `cellValue(ref)` / `cellValueAt(row, col)` & `resolveCellValue(cell, sharedStrings?, partPath?)`: Resolve semantic `ResolvedCellValue` (`value: CellValue`, `valueType: CellValueType`, `hasCachedValue`).
- Faithful Part models: `XmlPartModel`, `WorkbookPart`, `WorkbookPr`, `WorkbookSheetRef`, `SharedStringsPart`, `WorksheetPart`, `CellRange`, `SheetDimension`, `MergeCell`, `SheetFormatPr`, `Col`, `Row`, `Cell`, `CellType`, `CellFormula`, `FormulaType`.
- `XlsxError`, `XlsxErrorCode`, `XlsxErrorOptions`: Typed errors thrown on missing or invalid workbook, worksheet, shared strings, cell reference, cell value, or styles structures.

## License

MIT
