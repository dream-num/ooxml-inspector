# @ooxml-inspector/xlsx

English | [中文](./README.zh-CN.md)

Read-only SpreadsheetML (`.xlsx` / `.xlsm` / `.xltx`) inspector in pure TypeScript that delivers both high-level semantics and lossless low-level OOXML fidelity. Composes `@ooxml-inspector/opc`, `@ooxml-inspector/xml`, and `@ooxml-inspector/drawingml` behind a single `openWorkbook` entry point.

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
    // 1. Facade: inspect cells, resolved values, rows, and columns
    const cell = sheet.cell('C1');
    const val = sheet.cellValue('C1');
    console.log(cell?.ref, cell?.f?.text, val?.valueType, val?.value);

    // 2. Part Model: unwrapped features or exact OOXML attributes
    const frozenPane = sheet.part.sheetViews[0]?.pane;
    const xf = cell?.s !== undefined ? wb.stylesPart()?.cellXfs[cell.s] : undefined;
    console.log(frozenPane?.state, xf?.numFmtId);

    // 3. XML Tree & OPC: unmodeled blocks, <extLst> extensions, or arbitrary parts
    console.log(sheet.xmlDocument().findFirst('extLst')?.rawStr());
    console.log(wb.rawPackage.part('/xl/pivotTables/pivotTable1.xml')?.path);
}
```

## Three Inspection Levels (Facade → Part Model → XML Tree)

Start at the highest level that answers your question and drop down only when you need exact OOXML attributes or unmodeled parts:

| Level | When to Use | Entry Point & Guarantees |
| --- | --- | --- |
| **Facade** (Semantics) | Look up worksheets, cell values, rows, columns, and merged ranges | `Workbook`, `Sheet`, `resolveCellValue()`; sparse coordinate lookup and cross-part semantic value resolution (shared strings, numeric/bool, cached empty strings) |
| **Part Model** (1:1 OOXML) | Inspect features not wrapped by Facade, or verify exact OOXML attributes (styles, themes, drawings, charts, rich text runs, frozen panes, filters, conditional formatting, data validation, tables, comments, threaded comments, metadata, calcChain, docProps, external links, chartsheets, etc.) | `wb.part`, `sheet.part`, `wb.stylesPart()`, `wb.sharedStringsPart()`, `wb.themePart()`, `wb.metadataPart()`, `wb.calcChainPart()`, `wb.coreProperties()`, `wb.extendedPropertiesPart()`, `wb.customPropertiesPart()`, `wb.externalLinkParts()`, `wb.chartsheetParts()`, `wb.chartsheetDrawingPart(cs)`, `wb.drawingChartParts(drawing)`, `wb.personsPart()`, `sheet.tableParts()`, `sheet.commentsPart()`, `sheet.threadedCommentsPart()`, `sheet.drawingPart()`, `sheet.chartParts()`; streamed plain-data objects mapped 1:1 to OOXML tags and attributes, with omitted attributes kept as `undefined` |
| **XML Tree** (On-Demand Tree) | Inspect unmodeled elements, `<extLst>` extensions, or arbitrary package parts | Lazy cached Part-level namespace-aware `XmlDocument` / `XmlNode` via `xmlDocument()`, plus direct OPC access to any entry or `.rels` via `wb.rawPackage` |

## API Overview

### Opening a Workbook

- `openWorkbook(bytes, options?)` / `Workbook.open(bytes, options?)`: Synchronously opens a `.xlsx` / `.xlsm` / `.xltx` archive. `OpenWorkbookOptions.maxUncompressedBytes` defaults to 200 MiB.

### Facade (Common Queries)

- **`Workbook`**
  - Worksheet access: `sheets()`, `sheet(name)`, `sheetAt(index)` in `<sheets>` document order (filters out non-worksheet tabs such as chartsheets; `wb.part.sheets` preserves all declared entries).
  - Convenience accessors: `date1904`, `sharedStrings()` (decoded shared string table with single-pass `ST_Xstring` unescaping and `<rPh>` phonetic runs excluded).
  - Drill-down: `part` (`WorkbookPart`), `sharedStringsPart()`, `stylesPart()`, `themePart()`, `metadataPart()`, `calcChainPart()`, `coreProperties()`, `extendedPropertiesPart()`, `customPropertiesPart()`, `externalLinkParts()`, `chartsheetParts()`, `chartsheetDrawingPart(cs)`, `drawingChartParts(drawing)`, `personsPart()`, `xmlDocument()`, `rawPart`, `rawPackage`.
- **`Sheet`**
  - Metadata and common views: `name`, `sheetId`, `state`, `path`, `dimension`, `sheetFormatPr`, `cols`, `rows`, `mergeCells`.
  - Sparse lookup: `col(colIndex)`, `row(rowNumber)`, `cell(ref)`, `cellAt(row, col)`, `forEachCell(fn)`.
  - Semantic values: `cellValue(ref)`, `cellValueAt(row, col)` returning `ResolvedCellValue` (`value`, `valueType`, `hasCachedValue`).
  - Drill-down: `part` (`WorksheetPart`), `tableParts()`, `commentsPart()`, `threadedCommentsPart()`, `drawingPart()`, `chartParts()`, `xmlDocument()`, `rawPart`.
- **`resolveCellValue(cell, sharedStrings?, partPath?)`**: Standalone semantic value resolver for any `Cell`.
- **`richTextToPlainText(richText)`**: Extracts plain text from a `RichText` value (`sharedStringsPart().si[index]`, `cell.is`, or `commentsPart().commentList[index].text`), excluding `<rPh>` phonetic runs.
- **`drawingTextBodyToPlainText(textBody)`**: Extracts plain text from a DrawingML `DrawingTextBody` (`sp.txBody` in `DrawingPart`, or `tx.rich` after narrowing `ChartTitle.tx?.type === 'rich'` in `ChartPart`).

### Part Model (1:1 OOXML Models)

Every Part model extends `XmlPartModel` (`path`, `rawPart`, and lazy cached `xmlDocument()`). Related parts are streamed on demand only when requested:

| OOXML Part | Accessor | Model Type |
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
| `xl/drawings/drawing*.xml` | `sheet.drawingPart()`, `wb.chartsheetDrawingPart(cs)` | `DrawingPart` |
| `xl/charts/chart*.xml` | `sheet.chartParts()`, `wb.drawingChartParts(drawing)` | `ChartPart` |

Sub-element interfaces and enum types match ECMA-376 (and `[MS-XLSX]` for threaded comments/persons) element and attribute names and are exported from this package. Refer to the bundled TypeScript declarations (`.d.ts`) or IDE autocomplete for exact fields.

### Error Handling

- `XlsxError` (with `code: XlsxErrorCode` and optional `path`/`cellRef`): Thrown on missing or malformed workbook, worksheet, chartsheet, drawing (including DrawingML shape/text/fill validation errors inside `sheet.drawingPart()` / `wb.chartsheetDrawingPart(cs)`, wrapped as `INVALID_DRAWING` with the original `DrawingMlError` as `cause`), shared strings, styles, table, comments, threaded comments, persons, metadata, calcChain, extended/custom properties, external links, cell reference, or cell value structures.
- `DrawingMlError` (re-exported from `@ooxml-inspector/drawingml`, with `code: 'INVALID_THEME' | 'INVALID_DRAWING' | 'INVALID_CHART'`): Thrown directly by `wb.themePart()` (`INVALID_THEME`) and `sheet.chartParts()` / `wb.drawingChartParts(drawing)` (`INVALID_CHART`) on malformed theme or chart structures. (`docProps/core.xml` errors throw `OpcError` from `@ooxml-inspector/opc`; syntactically malformed XML throws `XmlError` from `@ooxml-inspector/xml`.)

## License

MIT
