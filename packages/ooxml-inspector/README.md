# ooxml-inspector

English | [中文](./README.zh-CN.md)

Top-level entry package for read-only OOXML inspection in pure TypeScript, delivering both high-level semantics and lossless low-level OOXML fidelity for programmatic reading, unit tests, evaluation pipelines, and verifying exported Office files.

Currently supports SpreadsheetML (`.xlsx` / `.xlsm` / `.xltx`, powered by `@ooxml-inspector/xlsx`). WordprocessingML (`.docx`) and PresentationML (`.pptx`) are not yet supported.

## Runtime & Dependencies

- **Runtimes**: Node.js 20+, Bun, and modern browsers (ESM, pure TypeScript/JavaScript, no native bindings).
- **Peer dependencies**: None.

## Installation

```bash
pnpm add ooxml-inspector
```

## Quick Start

```ts
import { readFileSync } from 'node:fs';
import { openWorkbook } from 'ooxml-inspector';

const bytes = readFileSync('report.xlsx');
const wb = openWorkbook(bytes);
const sheet = wb.sheet('Sheet1');

if (sheet) {
    const val = sheet.cellValue('A1');
    console.log(val?.valueType, val?.value);
}
```

## Three Inspection Levels (Facade → Part Model → XML Tree)

Start at the highest level that answers your question and drop down only when you need exact OOXML attributes or unmodeled parts:

| Level | When to Use | Entry Point & Guarantees |
| --- | --- | --- |
| **Facade** (Semantics) | Look up worksheets, cell values, formulas, rows, columns, and merged ranges | `Workbook`, `Sheet`, `resolveCellValue()`; sparse coordinate lookup and cross-part semantic value resolution (shared strings, numeric/bool, cached empty strings) |
| **Part Model** (1:1 OOXML) | Inspect features not wrapped by Facade, or verify exact OOXML attributes (styles, themes, drawings, charts, rich text runs, frozen panes, filters, conditional formatting, data validation, tables, comments, threaded comments, metadata, calcChain, docProps, external links, chartsheets, etc.) | `wb.part`, `sheet.part`, `wb.stylesPart()`, `wb.sharedStringsPart()`, `wb.themePart()`, `wb.metadataPart()`, `wb.calcChainPart()`, `wb.coreProperties()`, `wb.extendedPropertiesPart()`, `wb.customPropertiesPart()`, `wb.externalLinkParts()`, `wb.chartsheetParts()`, `wb.chartsheetDrawingPart(cs)`, `wb.drawingChartParts(drawing)`, `wb.personsPart()`, `sheet.tableParts()`, `sheet.commentsPart()`, `sheet.threadedCommentsPart()`, `sheet.drawingPart()`, `sheet.chartParts()`; streamed plain-data objects mapped 1:1 to OOXML tags and attributes, with omitted attributes kept as `undefined` |
| **XML Tree** (On-Demand Tree) | Inspect unmodeled elements, `<extLst>` extensions, or arbitrary package parts | Lazy cached Part-level namespace-aware `XmlDocument` / `XmlNode` via `xmlDocument()`, plus direct OPC access to any entry or `.rels` via `wb.rawPackage` |

## Common Inspection Tasks

### 1. Facade: Inspect Cells, Formulas, and Layout

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const sheet = wb.sheet('Summary');

if (sheet) {
    // Raw OOXML cell attributes (t, s, cm, vm, v, f) and cross-part resolved values
    const cell = sheet.cell('C2');
    const val = sheet.cellValue('C2');
    console.log(cell?.t, cell?.s, cell?.f?.text, cell?.f?.t);
    console.log(val?.valueType, val?.value, val?.hasCachedValue);

    // Worksheet layout and merged ranges
    console.log(sheet.dimension?.ref);
    console.log(sheet.col(1)?.width, sheet.row(2)?.ht, sheet.row(2)?.customHeight);
    console.log(sheet.mergeCells.map((m) => m.ref));

    // Iterate over all populated cells
    sheet.forEachCell((c) => {
        if (c.f) {
            console.log(c.ref, c.f.text);
        }
    });
}
```

### 2. Part Model: Inspect Styles, Sheet Features, Tables, and Comments

When Facade does not wrap a feature or when you want exact OOXML attributes, read the Part Model. Related parts (styles, tables, comments) are streamed and cached on demand.

```ts
import { openWorkbook } from 'ooxml-inspector';
import { richTextToPlainText } from 'ooxml-inspector/xlsx';

const wb = openWorkbook(bytes);
const sheet = wb.sheet('Summary');

if (sheet) {
    // Resolve cell style index `s` through xl/styles.xml (cellXfs -> fonts / fills / borders / numFmts)
    const styles = wb.stylesPart();
    const cell = sheet.cell('A1');
    const xf = cell?.s !== undefined ? styles?.cellXfs[cell.s] : undefined;
    const font = xf?.fontId !== undefined ? styles?.fonts[xf.fontId] : undefined;
    console.log(xf?.numFmtId, font?.name, font?.sz, font?.b);

    // Frozen panes, auto-filters, and conditional formatting
    console.log(sheet.part.sheetViews[0]?.pane?.state);
    console.log(sheet.part.autoFilter?.ref);
    console.log(sheet.part.conditionalFormattings.length);

    // Tables, notes (rich text), and threaded comments resolved lazily via worksheet relationships
    for (const table of sheet.tableParts()) {
        console.log(table.displayName, table.ref, table.tableColumns.map((col) => col.name));
    }
    const comments = sheet.commentsPart();
    console.log(
        comments?.authors,
        comments?.commentList.map((c) => [c.ref, richTextToPlainText(c.text)]),
    );
    console.log(sheet.threadedCommentsPart()?.threadedComments.map((tc) => [tc.ref, tc.text]));
}

// Workbook-level metadata, document properties, and defined names
console.log(wb.coreProperties()?.title, wb.extendedPropertiesPart()?.Application);
console.log(wb.part.definedNames.map((dn) => [dn.name, dn.text]));
console.log(wb.part.calcPr?.calcMode);
```

### 3. XML Tree & OPC: Inspect Unmodeled Features, Extensions, and Raw Parts

When inspecting extension blocks (`<extLst>`, `<mc:AlternateContent>`) or parts that do not yet have a typed model (such as `xl/pivotTables/pivotTable1.xml`), drop down to the Part's XML Tree (`xmlDocument()`) or `wb.rawPackage`:

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const sheet = wb.sheet('Summary');

if (sheet) {
    // Lazily parses and caches the Part's XmlDocument on first call
    const extLst = sheet.xmlDocument().findFirst('extLst');
    if (extLst) {
        console.log(extLst.rawStr());
    }
}

// Inspect any part or relationship directly from the underlying OPC Package
const pivot = wb.rawPackage.part('/xl/pivotTables/pivotTable1.xml');
if (pivot) {
    console.log(pivot.contentType, pivot.text());
}
```

### 4. Options and Error Handling

`openWorkbook(bytes, options?)` enforces a default 200 MiB uncompressed archive budget (`maxUncompressedBytes`). Import typed classes, interfaces, and `XlsxError` from the `ooxml-inspector/xlsx` subpath:

```ts
import { openWorkbook } from 'ooxml-inspector';
import { XlsxError, type Sheet, type StylesPart } from 'ooxml-inspector/xlsx';

try {
    const wb = openWorkbook(bytes, { maxUncompressedBytes: 50 * 1024 * 1024 });
    const sheet: Sheet | undefined = wb.sheetAt(0);
    const styles: StylesPart | undefined = wb.stylesPart();
    console.log(sheet?.name, styles?.cellXfs.length);
} catch (err) {
    if (err instanceof XlsxError) {
        console.error(err.code, err.path, err.message);
    }
}
```

## Public Exports & Related Packages

- **Root entry (`ooxml-inspector`)**: Exports `openWorkbook`, `OpenWorkbookOptions`, and the `xlsx` namespace (`@ooxml-inspector/xlsx`).
- **Subpath (`ooxml-inspector/xlsx`)**: Re-exports all public symbols from `@ooxml-inspector/xlsx` (Facade, Part Model, helpers, `XlsxError`, and `DrawingMlError`; refer to `.d.ts` and IDE autocomplete for exact OOXML fields).
- **Standalone lower-level packages**: Install `@ooxml-inspector/opc` or `@ooxml-inspector/xml` directly when you only need OPC container or XML inspection, or `@ooxml-inspector/xlsx` directly for SpreadsheetML alone.

## Supported Formats

| Format | Status | Underlying Package |
| --- | --- | --- |
| `.xlsx` / `.xlsm` / `.xltx` | Supported | `@ooxml-inspector/xlsx` |
| `.docx` | Not yet supported | — |
| `.pptx` | Not yet supported | — |

## License

MIT
