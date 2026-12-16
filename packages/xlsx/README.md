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
const ws = wb.worksheet('Sheet1');

if (ws) {
    // 1. Facade: inspect cells, resolved values, rows, and columns
    const cell = ws.cell('C1');
    const val = ws.cellValue('C1');
    console.log(cell?.ref, cell?.f?.text, val?.valueType, val?.value);

    // 2. Part Model: unwrapped features or exact OOXML attributes
    const frozenPane = ws.part.sheetViews[0]?.pane;
    const xf = cell?.s !== undefined ? wb.parts.styles()?.cellXfs[cell.s] : undefined;
    console.log(frozenPane?.state, xf?.numFmtId);

    // 3. XML Tree & OPC: unmodeled blocks, <extLst> extensions, or arbitrary parts
    console.log(ws.xmlDocument().findFirst('extLst')?.rawStr());
    console.log(wb.rawPackage.part('/xl/pivotTables/pivotTable1.xml')?.path);
}
```

## Three Inspection Levels (Facade → Part Model → XML Tree)

Start at the highest level that answers your question and drop down only when you need exact OOXML attributes or unmodeled parts:

| Level | When to Use | Entry Point & Guarantees |
| --- | --- | --- |
| **Facade** (`F*` Semantics) | Look up tabs, worksheets, chartsheets, active tab, defined names, tables, cell values, rows, columns, and merged ranges | `FWorkbook`, `FWorksheet`, `FChartsheet`, `FSheet`, `resolveCellValue()`; case-insensitive lookups, sparse coordinate lookup, and cross-part semantic value resolution (shared strings, numeric/bool, cached empty strings) |
| **Part Model** (1:1 OOXML) | Inspect features not wrapped by Facade, verify exact OOXML attributes (styles, themes, drawings, charts, rich text runs, frozen panes, filters, conditional formatting, data validation, tables, comments, threaded comments, metadata, calcChain, docProps, external links, chartsheets, etc.), or read Part-level `extLst` extensions | `wb.parts.*` (`workbook`, `styles()`, `sharedStrings()`, `theme()`, `metadata()`, `calcChain()`, `coreProperties()`, `extendedProperties()`, `customProperties()`, `externalLinks()`, `persons()`), `ws.part`, `cs.part`, `ws.tableParts()`, `ws.commentsPart()`, `ws.threadedCommentsPart()`, `ws.drawingPart()`, `ws.chartParts()`, `cs.drawingPart()`, `cs.chartParts()`; streamed plain-data objects mapped 1:1 to OOXML tags and attributes, with omitted attributes kept as `undefined` and Part-level `extLst` exposed as typed branches or `XmlNode` fallbacks |
| **XML Tree** (On-Demand Tree) | Inspect unmodeled elements, `<mc:AlternateContent>`, sub-element extensions, or arbitrary package parts | Lazy cached Part-level namespace-aware `XmlDocument` / `XmlNode` via `xmlDocument()`, plus direct OPC access to any entry or `.rels` via `wb.rawPackage` |

## API Overview

### Opening a Workbook

- `openWorkbook(bytes, options?)` / `FWorkbook.open(bytes, options?)`: Synchronously opens a `.xlsx` / `.xlsm` / `.xltx` archive. `OpenWorkbookOptions.maxUncompressedBytes` defaults to 200 MiB.

### Facade (`F*` Common Queries)

- **`FWorkbook`**
  - Unified `<sheets>` tab view (0-based `tabIndex` matches OOXML `activeTab` and `localSheetId`; case-insensitive name lookups): `tabs` (zero-parse `readonly WorkbookTab[]`), `hasSheet(name)`, `sheet(name)`, `sheetAt(tabIndex)`, `sheets()`, and `activeSheet()` (resolved from `bookViews[0]?.activeTab ?? 0`, returning `FSheet = FWorksheet | FChartsheet`).
  - Filtered worksheet projection (case-insensitive): `worksheetNames`, `hasWorksheet(name)`, `worksheet(name)`, `worksheetAt(index)`, `worksheets()`.
  - Filtered chartsheet projection (case-insensitive): `chartsheetNames`, `hasChartsheet(name)`, `chartsheet(name)`, `chartsheetAt(index)`, `chartsheets()`.
  - Workbook-level lookups & semantics: `definedName(name, options?)`, `definedNames(options?)` (sheet-local shadows global), `table(name)`, `tables()`, `person(id)`, `sharedStrings()` (decoded shared string table with single-pass `ST_Xstring` unescaping and `<rPh>` excluded), `date1904`.
  - Part Model & XML/OPC drill-down: `parts` (`WorkbookParts`: `workbook`, `sharedStrings()`, `styles()`, `theme()`, `metadata()`, `calcChain()`, `coreProperties()`, `extendedProperties()`, `customProperties()`, `externalLinks()`, `persons()`), `xmlDocument()`, `rawPart`, `rawPackage`.
- **`FWorksheet`** (`kind: 'worksheet'`, `tabIndex`)
  - Metadata and common views: `name`, `sheetId`, `state`, `path`, `dimension`, `sheetFormatPr`, `cols`, `rows`, `mergeCells`.
  - Sparse lookup: `col(colIndex)`, `row(rowNumber)`, `cell(ref)`, `cellAt(row, col)`, `forEachCell(fn)`.
  - Semantic values: `cellValue(ref)`, `cellValueAt(row, col)` returning `ResolvedCellValue` (`value`, `valueType`).
  - Drill-down: `part` (`WorksheetPart`), `tableParts()`, `commentsPart()`, `threadedCommentsPart()`, `drawingPart()`, `chartParts()`, `xmlDocument()`, `rawPart`.
- **`FChartsheet`** (`kind: 'chartsheet'`, `tabIndex`)
  - Metadata and drill-down: `name`, `sheetId`, `state`, `path`, `part` (`ChartsheetPart`), `drawingPart()`, `chartParts()`, `xmlDocument()`, `rawPart`.
- **`FSheet`**: Discriminated union `FWorksheet | FChartsheet` (`sheet.kind === 'worksheet' | 'chartsheet'`).
- **`resolveCellValue(cell, sharedStrings?, partPath?)`**: Standalone semantic value resolver for any `Cell`.
- **`richTextToPlainText(richText)`**: Extracts plain text from a `RichText` value (`wb.parts.sharedStrings()?.si[index]`, `cell.is`, or `ws.commentsPart()?.commentList[index].text`), excluding `<rPh>` phonetic runs.
- **`drawingTextBodyToPlainText(textBody)`**: Extracts plain text from a DrawingML `DrawingTextBody` (`sp.txBody` in `DrawingPart`, or `tx.rich` after narrowing `ChartTitle.tx?.type === 'rich'` in `ChartPart`).

### Part Model (1:1 OOXML Models)

Every Part model extends `XmlPartModel` (`path`, `rawPart`, and lazy cached `xmlDocument()`). Related parts are streamed on demand only when requested:

| OOXML Part | Accessor | Model Type |
| --- | --- | --- |
| `xl/workbook.xml` | `wb.parts.workbook` | `WorkbookPart` |
| `xl/sharedStrings.xml` | `wb.parts.sharedStrings()` | `SharedStringsPart` |
| `xl/styles.xml` | `wb.parts.styles()` | `StylesPart` |
| `xl/worksheets/sheet*.xml` | `ws.part` | `WorksheetPart` |
| `xl/tables/table*.xml` | `ws.tableParts()` | `TablePart` |
| `xl/comments*.xml` | `ws.commentsPart()` | `CommentsPart` |
| `xl/metadata.xml` | `wb.parts.metadata()` | `MetadataPart` |
| `xl/calcChain.xml` | `wb.parts.calcChain()` | `CalcChainPart` |
| `docProps/core.xml` | `wb.parts.coreProperties()` | `CoreProperties` |
| `docProps/app.xml` | `wb.parts.extendedProperties()` | `ExtendedPropertiesPart` |
| `docProps/custom.xml` | `wb.parts.customProperties()` | `CustomPropertiesPart` |
| `xl/externalLinks/externalLink*.xml` | `wb.parts.externalLinks()` | `ExternalLinkPart` |
| `xl/chartsheets/sheet*.xml` | `cs.part` | `ChartsheetPart` |
| `xl/threadedComments/threadedComment*.xml` | `ws.threadedCommentsPart()` | `ThreadedCommentsPart` |
| `xl/persons/person.xml` | `wb.parts.persons()` | `PersonsPart` |
| `xl/theme/theme*.xml` | `wb.parts.theme()` | `ThemePart` |
| `xl/drawings/drawing*.xml` | `ws.drawingPart()`, `cs.drawingPart()` | `DrawingPart` |
| `xl/charts/chart*.xml` | `ws.chartParts()`, `cs.chartParts()` | `ChartPart` |

Sub-element interfaces and enum types match ECMA-376 (and `[MS-XLSX]` for threaded comments/persons/dynamic arrays) element and attribute names and are exported from this package. Part Models with `<extLst>` expose modeled extensions as strongly typed discriminated union branches (e.g., `DynamicArrayPropertiesExtension` in `MetadataPart`) and preserve unknown extensions losslessly as `UnknownExtension` (`{ type: 'unknown', uri, node: XmlNode }`). Refer to the bundled TypeScript declarations (`.d.ts`) or IDE autocomplete for exact fields.

### Error Handling

- `XlsxError` (with `code: XlsxErrorCode` and optional `path`/`cellRef`): Thrown on missing or malformed workbook (including passing an `FSheet` from another `FWorkbook` to `definedName()`/`definedNames()`), worksheet, chartsheet, drawing (including DrawingML shape/text/fill validation errors inside `ws.drawingPart()` / `cs.drawingPart()`, wrapped as `INVALID_DRAWING` with the original `DrawingMlError` as `cause`), shared strings, styles, table, comments, threaded comments, persons, metadata, calcChain, extended/custom properties, external links, cell reference, or cell value structures.
- `DrawingMlError` (re-exported from `@ooxml-inspector/drawingml`, with `code: 'INVALID_THEME' | 'INVALID_DRAWING' | 'INVALID_CHART'`): Thrown directly by `wb.parts.theme()` (`INVALID_THEME`) and `ws.chartParts()` / `cs.chartParts()` (`INVALID_CHART`) on malformed theme or chart structures. (`docProps/core.xml` errors throw `OpcError` from `@ooxml-inspector/opc`; syntactically malformed XML throws `XmlError` from `@ooxml-inspector/xml`.)

## License

MIT
