# ooxml-inspector

English | [中文](./README.zh-CN.md)

Top-level entry package for read-only OOXML inspection in pure TypeScript, delivering both high-level semantics and lossless low-level OOXML fidelity for programmatic reading, unit tests, evaluation pipelines, and verifying exported Office files.

Currently supports SpreadsheetML (`.xlsx` / `.xlsm` / `.xltx`, powered by `@ooxml-inspector/xlsx`) and PresentationML presentation, slide, notes slide, layout, master, theme, and chart inspection (`.pptx` / `.pptm` / `.potx`, powered by `@ooxml-inspector/pptx`). WordprocessingML (`.docx`) is not yet supported.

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
const ws = wb.worksheet('Sheet1');

if (ws) {
    const cell = ws.cell('A1');
    console.log(cell.valueType, cell.value);
}
```

Open a presentation from the root entry to inspect its masters, layouts, theme, and each slide’s slide number, hidden state, canvas objects, shape text, notes slide, layout, master, theme, and standard charts in document order.

```ts
import { readFileSync } from 'node:fs';
import { openPresentation } from 'ooxml-inspector';

const pres = openPresentation(readFileSync('slides.pptx'));
console.log(pres.parts.slideMasters(), pres.parts.slideLayouts(), pres.parts.theme());
for (const slide of pres.slides()) {
    console.log(slide.slideNumber, slide.hidden, slide.objects().map(o => o.kind));
    for (const shape of slide.shapes()) console.log(shape.name, shape.text());
    console.log(slide.parts.notesSlide()?.cSld.spTree.children);
    console.log(slide.parts.slideLayout()?.cSld.name, slide.parts.slideMaster()?.clrMap, slide.parts.theme());
    console.log(slide.slideId, slide.parts.slide.cSld.spTree.children, slide.parts.charts());
}
```

## Three Inspection Levels (Facade → Part Model → XML Tree)

Start at the highest level that answers your question and drop down only when you need exact OOXML attributes or unmodeled parts:

| Level | When to Use | Entry Point & Guarantees |
| --- | --- | --- |
| **Facade** (`F*` Semantics) | Look up tabs, worksheets, chartsheets, active tab, defined names, styles, tables, ranges, cell values, formulas, hyperlinks, data validation and conditional formatting (standard and x14), comments, drawing objects, rows, columns, and merged ranges | `FWorkbook`, `FWorksheet`, `FChartsheet`, `FSheet`, `FRange`, `FCell`, `FRow`, `FCol`, `FFormula`, `FDrawingObject` (`FDrawingShape`, `FDrawingPicture`, `FDrawingConnector`, `FDrawingGroupShape`, `FDrawingGraphicFrame`, `FDrawingContentPart`), `FDeclaredStyle`, `FStyle`, `FNamedStyle`, `FDifferentialStyle`, `FNumberFormat`, `FFont`, `FFill`, `FBorder`, `FAlignment`, `FProtection`, `FStyleColor`, `FHyperlink`, `FDataValidation`, `FConditionalFormatting`, `FConditionalFormattingRule`, `FComment`, `FThreadedComment`; case-insensitive lookups, sparse coordinate lookup, MCE branch folding, and cross-part semantic resolution |
| **Part Model** (1:1 OOXML) | Inspect features not wrapped by Facade, verify exact OOXML attributes (styles, themes, drawings, charts, rich text runs, frozen panes, filters, conditional formatting, data validation, tables, comments, threaded comments, metadata, calcChain, docProps, external links, chartsheets, etc.), or read Part-level `extLst` extensions | `wb.parts.*`, `ws.parts.*`, `cs.parts.*`, and element-level `.partModel`; streamed plain-data objects mapped 1:1 to OOXML tags and attributes, with omitted attributes kept as `undefined` and Part-level `extLst` exposed as typed branches or `XmlNode` fallbacks |
| **XML Tree** (On-Demand Tree) | Inspect unmodeled elements, `<mc:AlternateContent>`, sub-element extensions, or arbitrary package parts | Lazy cached Part-level namespace-aware `XmlDocument` / `XmlNode` via `xmlDocument()`, plus direct OPC access to any entry or `.rels` via `wb.rawPackage` |

## Common Inspection Tasks

### 1. Facade: Inspect Cells, Formulas, and Layout

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const ws = wb.worksheet('Summary');

if (ws) {
    // Cell semantic value, formula, cross-part lookups, and raw OOXML attributes via .partModel
    const cell = ws.cell('C2');
    console.log(cell.valueType, cell.value, cell.formula()?.text);
    console.log(cell.hyperlink()?.target, cell.comment()?.author, cell.comment()?.text);
    console.log(cell.partModel?.t, cell.partModel?.s);

    // Worksheet bounds, range values, layout, and merged ranges
    console.log(
        cell.style()?.font?.name,
        cell.style()?.numFmt.formatCode,
        cell.style()?.namedStyle?.name,
        cell.declaredStyle()?.index,
        ws.row(2).declaredStyle()?.index,
        ws.col('C').declaredStyle()?.index,
    );
    console.log(ws.dimension()?.ref, ws.usedRange()?.ref);
    console.log(ws.range('A1:C3').values());
    console.log(ws.col('A').width, ws.row(2).height, ws.mergedRanges().map((m) => m.ref));

    // Sparse iteration over all populated cells
    for (const c of ws.iterCells()) {
        const formula = c.formula();
        if (formula) {
            console.log(c.ref, formula.type, formula.text, c.value);
        }
    }
}

// Unified tab view and workbook-level lookups (case-insensitive)
const active = wb.activeSheet();
console.log(active?.kind, active?.name, active?.tabIndex);
console.log(wb.definedName('TaxRate', { sheet: 'Summary' })?.text);
console.log(wb.table('SalesTable')?.worksheet.name);
```

### 2. Part Model: Inspect Styles, Sheet Features, Tables, and Comments

When Facade does not wrap a feature or when you want exact OOXML attributes, read the Part Model. Related parts (styles, tables, comments) are streamed and cached on demand.

```ts
import { openWorkbook } from 'ooxml-inspector';
import { richTextToPlainText } from 'ooxml-inspector/xlsx';

const wb = openWorkbook(bytes);
const ws = wb.worksheet('Summary');

if (ws) {
    // Resolve cell style index `s` through xl/styles.xml (cellXfs -> fonts / fills / borders / numFmts)
    const styles = wb.parts.styles();
    const s = ws.cell('A1').partModel?.s;
    const xf = s !== undefined ? styles?.cellXfs[s] : undefined;
    const font = xf?.fontId !== undefined ? styles?.fonts[xf.fontId] : undefined;
    console.log(xf?.numFmtId, font?.name, font?.sz, font?.b);

    // Frozen panes, auto-filters, and conditional formatting via ws.parts
    console.log(ws.parts.worksheet.sheetViews[0]?.pane?.state);
    console.log(ws.parts.worksheet.autoFilter?.ref);
    console.log(ws.parts.worksheet.conditionalFormattings.length);

    // Tables, notes (rich text), and threaded comments resolved lazily via ws.parts
    for (const table of ws.parts.tables()) {
        console.log(table.displayName, table.ref, table.tableColumns.map((col) => col.name));
    }
    const comments = ws.parts.comments();
    console.log(
        comments?.authors,
        comments?.commentList.map((c) => [c.ref, richTextToPlainText(c.text)]),
    );
    console.log(ws.parts.threadedComments()?.threadedComments.map((tc) => [tc.ref, tc.text]));
}

// Workbook-level metadata, document properties, and defined names via wb.parts
console.log(wb.parts.coreProperties()?.title, wb.parts.extendedProperties()?.Application);
console.log(wb.parts.workbook.definedNames.map((dn) => [dn.name, dn.text]));
console.log(wb.parts.workbook.calcPr?.calcMode);
```

### 3. XML Tree & OPC: Inspect Unmodeled Features, Extensions, and Raw Parts

When inspecting extension blocks (`<extLst>`, `<mc:AlternateContent>`) or arbitrary/unmodeled parts (such as `customXml/item1.xml`), drop down to the Part's XML Tree (`xmlDocument()`) or `wb.rawPackage`:

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const ws = wb.worksheet('Summary');

if (ws) {
    // Lazily parses and caches the Part's XmlDocument on first call
    const extLst = ws.xmlDocument().findFirst('extLst');
    if (extLst) {
        console.log(extLst.rawStr());
    }
}

// Inspect any part or relationship directly from the underlying OPC Package
const customXml = wb.rawPackage.part('/customXml/item1.xml');
if (customXml) {
    console.log(customXml.contentType, customXml.text());
}
```

### 4. Options and Error Handling

`openWorkbook(bytes, options?)` enforces a default 200 MiB uncompressed archive budget (`maxUncompressedBytes`). Import typed classes, interfaces, and `XlsxError` from the `ooxml-inspector/xlsx` subpath:

```ts
import { openWorkbook } from 'ooxml-inspector';
import { XlsxError, type FWorksheet, type StylesPart } from 'ooxml-inspector/xlsx';

try {
    const wb = openWorkbook(bytes, { maxUncompressedBytes: 50 * 1024 * 1024 });
    const ws: FWorksheet | undefined = wb.worksheetAt(0);
    const styles: StylesPart | undefined = wb.parts.styles();
    console.log(ws?.name, styles?.cellXfs.length);
} catch (err) {
    if (err instanceof XlsxError) {
        console.error(err.code, err.path, err.message);
    }
}
```

## Public Exports & Related Packages

- **Root entry (`ooxml-inspector`)**: Exports `openWorkbook`, `OpenWorkbookOptions`, `xlsx` (`@ooxml-inspector/xlsx`), `openPresentation`, `OpenPresentationOptions`, and `pptx` (`@ooxml-inspector/pptx`).
- **Subpaths (`ooxml-inspector/xlsx`, `ooxml-inspector/pptx`)**: Re-export all public symbols from `@ooxml-inspector/xlsx` and `@ooxml-inspector/pptx` respectively (refer to `.d.ts` and IDE autocomplete for exact OOXML fields).
- **Standalone lower-level packages**: Install `@ooxml-inspector/opc`, `@ooxml-inspector/xml`, or `@ooxml-inspector/formula` directly when you only need OPC container, XML, or SpreadsheetML formula inspection, or `@ooxml-inspector/xlsx` / `@ooxml-inspector/pptx` directly for a single format.

## Supported Formats

| Format | Status | Underlying Package |
| --- | --- | --- |
| `.xlsx` / `.xlsm` / `.xltx` | Supported | `@ooxml-inspector/xlsx` |
| `.pptx` / `.pptm` / `.potx` | `FPresentation`, `FSlide`, `FSlideObject` (`FShape`, `FPicture`, `FConnector`, `FGroupShape`, `FGraphicFrame`, `FContentPart`), `NotesSlidePart`, `NotesMasterPart`, `HandoutMasterPart`, `SlideLayoutPart`, `SlideMasterPart`, `ThemePart`, `slide.parts.charts()`, and `slide.parts.chartExs()` | `@ooxml-inspector/pptx` |
| `.docx` | Not yet supported | — |

## License

MIT
