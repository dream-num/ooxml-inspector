# @ooxml-inspector/xlsx

English | [中文](./README.zh-CN.md)

Pure TypeScript read-only Excel (`.xlsx` / `.xlsm` / `.xltx`) inspection library for tests, evaluations, and export verification, providing both high-level semantic queries and lossless low-level OOXML details without manually wiring OPC or XML parsers.

## Runtime & Dependencies

- **Runtime**: Node.js 20+, Bun, and modern browsers (ESM, pure JS/TS, no native bindings).
- **Peer Dependencies**: None.

## Installation

```bash
pnpm add @ooxml-inspector/xlsx
```

If you also inspect `.pptx` or `.docx` files, install the umbrella package `ooxml-inspector`.

## Quick Start

```ts
import { readFileSync } from 'node:fs';
import { openWorkbook } from '@ooxml-inspector/xlsx';

const wb = openWorkbook(readFileSync('report.xlsx'));
const ws = wb.worksheet('Summary');

if (ws) {
    const cell = ws.cell('C2');
    console.log(cell.valueType, cell.value);      // Semantic type & value (resolves sharedStrings)
    console.log(cell.formula()?.text);            // Formula text (expands shared formulas)
    console.log(cell.style()?.font?.name);        // Coordinate base style
    console.log(cell.style()?.numFmt.formatCode); // Number format code (incl. universal built-ins)
    console.log(ws.range('A1:C3').values());      // 2D value matrix
}
```

## Three Inspection Levels

Drop down only as far as your check requires; unaccessed related parts are never parsed:

| Level | When to Use | Entry Point |
| --- | --- | --- |
| **Facade** (`F*` Semantics) | Look up sheets, cell values, rich values and in-cell images, expanded formulas, coordinate styles, data validations, conditional formatting, drawing objects, hyperlinks, and comments | `FWorkbook` and derived facades from `openWorkbook()` |
| **Part Model** (1:1 OOXML) | Verify raw OOXML attributes, read pivot tables/slicers/query tables/controls, or inspect `<extLst>` extensions | `wb.parts.*`, `ws.parts.*`, `cs.parts.*`, and element `.partModel` |
| **XML Tree & OPC** | Inspect unmodeled sections, raw `<mc:AlternateContent>` branches, or arbitrary package parts | `xmlDocument()` (lazy cached per part), `wb.rawPackage` |

## Common Inspection Tasks

### 1. Cells, Formulas, and Sheet Rules

```ts
const wb = openWorkbook(bytes);
const ws = wb.worksheet('Summary')!;

// Tabs, ranges, and sparse iteration
console.log(wb.tabs.map((t) => [t.tabIndex, t.kind, t.name]));
console.log(ws.dimension()?.ref, ws.usedRange()?.ref);
for (const cell of ws.iterCells()) {
    console.log(cell.ref, cell.value);
    const rv = cell.richValue();
    console.log(rv?.imagePart()?.path);
}

// Formulas: expands shared formulas, resolves array/dataTable masters, detects dynamic arrays
const f = ws.cell('D5').formula();
console.log(f?.type, f?.text, f?.isMaster, f?.isDynamic, f?.range?.ref);

// Table ranges use normalized addresses. The original ref is on partModel.
const table = wb.table('OrdersTable');
console.log(table?.worksheet.name, table?.range.ref, table?.partModel.ref);
console.log(table?.column('Price')?.dataRange?.ref, table?.totalsRange?.ref);

// Data validations & conditional formatting (both standard and x14 rules)
console.log(ws.cell('B2').dataValidations().map((dv) => [dv.source, dv.type, dv.formula1]));
console.log(ws.cell('B2').conditionalFormattings().map((cf) => [cf.source, cf.rules.length]));

// Row/column dimensions, merged ranges, hyperlinks, and comments
console.log(ws.row(2).height, ws.col('B').width);
console.log(ws.cell('A1').mergedRange()?.ref);
console.log(ws.cell('E2').hyperlink()?.target, ws.cell('E2').comment()?.text);
```

For cells with in-cell images, `cell.value === '#VALUE!'` still holds, and `ws.pictures()` lists only floating pictures.

### 2. Coordinate Styles vs. Direct Style Declarations

```ts
const cell = ws.cell('B4');

// cell.style(): resolves base coordinate style via cell -> row(customFormat) -> col -> cellXfs[0]
const style = cell.style();
console.log(style?.font?.name, style?.font?.bold, style?.font?.color?.rgb);
console.log(style?.fill?.patternType, style?.fill?.fgColor?.rgb);
console.log(style?.border?.bottom?.hasLine, style?.border?.bottom?.style);
console.log(style?.numFmt.id, style?.numFmt.formatCode);
console.log(style?.namedStyle?.name);

// declaredStyle(): inspects only the explicit XF index on that cell/row/col (undefined if omitted)
console.log(cell.declaredStyle()?.index, ws.row(4).declaredStyle()?.index);

// Workbook default style and named styles
console.log(wb.defaultStyle()?.font?.name, wb.normalStyle()?.name);
```

### 3. Drawing Objects, Pictures, and Charts

```ts
// drawingObjects() folds supported MCE branches while preserving group hierarchy (FWorksheet & FChartsheet)
for (const obj of ws.drawingObjects()) {
    if (obj.kind === 'shape') console.log(obj.name, obj.text(), obj.anchor?.type);
    if (obj.kind === 'picture') console.log(obj.name, obj.imagePart()?.path, obj.imageLink());
    if (obj.kind === 'graphicFrame') console.log(obj.chart()?.path, obj.chartEx()?.path);
}

// Sheet objects and parts owned by an ordinary chart
console.log(ws.shapes().length, ws.pictures().length);
const chart = ws.parts.charts()[0];
if (chart) {
    console.log(wb.parts.chartDrawing(chart)?.anchors.length);
    console.log(wb.parts.chartStyle(chart)?.id, wb.parts.chartColorStyle(chart)?.meth);
    console.log(wb.parts.chartThemeOverride(chart)?.clrScheme?.accent1);
}
```

### 4. Part Model, XML Tree, and OPC Escape Hatches

```ts
import { openWorkbook, richTextToPlainText } from '@ooxml-inspector/xlsx';

const wb = openWorkbook(bytes);
const ws = wb.worksheet('Summary')!;

// Part Model: 1:1 faithful OOXML declarations
console.log(ws.parts.worksheet.sheetViews[0]?.pane?.state);
console.log(ws.parts.tables().map((t) => [t.displayName, t.ref]));
console.log(ws.parts.pivotTables().map((pt) => [pt.name, pt.location.ref]));
console.log(ws.parts.comments()?.commentList.map((c) => [c.ref, richTextToPlainText(c.text)]));

// XML Tree: lazily parses and caches the Part XmlDocument on first call
console.log(ws.xmlDocument().findFirst('extLst')?.rawStr());

// OPC Package: read any arbitrary part in the archive
console.log(wb.rawPackage.part('/customXml/item1.xml')?.text());
```

## Supported Parts

All reads enter through `openWorkbook(bytes, options?)` (`maxUncompressedBytes` defaults to `200 MiB`); see the bundled TypeScript declarations (`.d.ts`) for exact method signatures, enums, and fields. Every Part Model (except OPC `CoreProperties`) implements `XmlPartModel` (`path`, `rawPart`, `diagnostics`, `xmlDocument()`). Modeled `<extLst>` entries are typed discriminated unions; unmodeled entries are preserved losslessly as `UnknownExtension`.

| OOXML Part | Accessor | Model Type |
| --- | --- | --- |
| `xl/workbook.xml` | `wb.parts.workbook` | `WorkbookPart` |
| `xl/sharedStrings.xml` | `wb.parts.sharedStrings()` | `SharedStringsPart` |
| `xl/styles.xml` | `wb.parts.styles()` | `StylesPart` |
| `xl/featurePropertyBag/featurePropertyBag.xml` | `wb.parts.featurePropertyBags()` | `FeaturePropertyBagsPart` |
| `xl/worksheets/sheet*.xml` | `ws.parts.worksheet` | `WorksheetPart` |
| `xl/chartsheets/sheet*.xml` | `cs.parts.chartsheet` | `ChartsheetPart` |
| `xl/tables/table*.xml` | `ws.parts.tables()` | `TablePart` |
| `xl/tables/tableSingleCells*.xml` | `ws.parts.singleXmlCells()` | `SingleXmlCellsPart` |
| `xl/queryTables/queryTable*.xml` | `ws.parts.queryTables()` | `QueryTablePart` |
| `xl/pivotTables/pivotTable*.xml` | `wb.parts.pivotTables()` (explicit x15 references) / `ws.parts.pivotTables()` (worksheet relationships) | `PivotTablePart` |
| `xl/pivotCache/pivotCacheDefinition*.xml` | `wb.parts.pivotCacheDefinition(cacheId)` / `pivotCacheDefinitions()` | `PivotCacheDefinitionPart` |
| `xl/pivotCache/pivotCacheRecords*.xml` | `wb.parts.pivotCacheRecords(cacheId)` | `PivotCacheRecordsPart` |
| `xl/slicers/slicer*.xml` | `ws.parts.slicers()` | `SlicersPart` |
| `xl/slicerCaches/slicerCache*.xml` | `wb.parts.slicerCaches()` | `SlicerCacheDefinitionPart` |
| `xl/timelines/timeline*.xml` | `ws.parts.timelines()` | `TimelinesPart` |
| `xl/timelineCaches/timelineCache*.xml` | `wb.parts.timelineCaches()` | `TimelineCacheDefinitionPart` |
| `xl/comments*.xml` | `ws.parts.comments()` | `CommentsPart` |
| `xl/drawings/vmlDrawing*.vml` | `ws.parts.legacyDrawing()` / `ws.parts.legacyDrawingHF()` / `cs.parts.legacyDrawingHF()` | `VmlDrawingPart` |
| `xl/namedSheetViews/namedSheetView*.xml` | `ws.parts.namedSheetViews()` | `NamedSheetViewsPart` |
| `xl/threadedComments/threadedComment*.xml` | `ws.parts.threadedComments()` | `ThreadedCommentsPart` |
| `xl/persons/person.xml` | `wb.parts.persons()` | `PersonsPart` |
| `xl/metadata.xml` | `wb.parts.metadata()` | `MetadataPart` |
| `xl/richData/rdrichvalue.xml` | `wb.parts.richValueData()` | `RichValueDataPart` |
| `xl/richData/rdrichvaluestructure.xml` | `wb.parts.richValueStructure()` | `RichValueStructurePart` |
| `xl/richData/rdRichValueTypes.xml` | `wb.parts.richValueTypes()` | `RichValueTypesPart` |
| `xl/richData/richValueRel.xml` | `wb.parts.richValueRels()` | `RichValueRelsPart` |
| `xl/calcChain.xml` | `wb.parts.calcChain()` | `CalcChainPart` |
| `xl/volatileDependencies.xml` | `wb.parts.volatileDependencies()` | `VolatileDependenciesPart` |
| `xl/connections.xml` | `wb.parts.connections()` | `ConnectionsPart` |
| `xl/xmlMaps.xml` | `wb.parts.xmlMaps()` | `XmlMapsPart` |
| `xl/externalLinks/externalLink*.xml` | `wb.parts.externalLinks()` | `ExternalLinkPart` |
| `xl/ctrlProps/ctrlProp*.xml` | `ws.parts.formControlProperties(rId?)` | `FormControlPropertiesPart` |
| `xl/drawings/drawing*.xml` | `ws.parts.drawing()` / `cs.parts.drawing()` / `ws.parts.drawingHF()` / `cs.parts.drawingHF()` | `DrawingPart` |
| `xl/diagrams/data*.xml` | `ws.parts.diagramData()` / `cs.parts.diagramData()` | `DiagramDataPart` |
| `xl/diagrams/drawing*.xml` | `ws.parts.diagramDrawings()` / `cs.parts.diagramDrawings()` | `DiagramDrawingPart` |
| `xl/diagrams/layout*.xml` | `ws.parts.diagramLayouts()` / `cs.parts.diagramLayouts()` | `DiagramLayoutPart` |
| `xl/diagrams/colors*.xml` | `ws.parts.diagramColors()` / `cs.parts.diagramColors()` | `DiagramColorsPart` |
| `xl/diagrams/quickStyle*.xml` | `ws.parts.diagramQuickStyles()` / `cs.parts.diagramQuickStyles()` | `DiagramQuickStylePart` |
| `xl/theme/theme*.xml` | `wb.parts.theme()` | `ThemePart` |
| `xl/charts/chart*.xml` | `ws.parts.charts()` / `cs.parts.charts()` | `ChartPart` |
| `xl/charts/chartEx*.xml` | `ws.parts.chartExs()` / `cs.parts.chartExs()` | `ChartExPart` |
| `xl/drawings/drawing*.xml` | `wb.parts.chartDrawing(chart)` | `ChartDrawingPart` |
| `xl/charts/style*.xml` | `wb.parts.chartStyle(chart)` | `ChartStylePart` |
| `xl/charts/colors*.xml` | `wb.parts.chartColorStyle(chart)` | `ChartColorStylePart` |
| `xl/theme/themeOverride*.xml` | `wb.parts.chartThemeOverride(chart)` | `ThemeOverridePart` |
| `docProps/core.xml` | `wb.parts.coreProperties()` | `CoreProperties` |
| `docProps/app.xml` | `wb.parts.extendedProperties()` | `ExtendedPropertiesPart` |
| `docProps/custom.xml` | `wb.parts.customProperties()` | `CustomPropertiesPart` |

Also exports 3 standalone helpers: `resolveCellValue`, `richTextToPlainText`, and `drawingTextBodyToPlainText`.

For `t="d"`, `cell.value` returns an Excel serial number using the workbook’s date system. Read `cell.partModel?.v` for the original ISO 8601 text. The standalone helper takes named options, as in `resolveCellValue(cell, { date1904: wb.date1904, sharedStrings, partPath })`. The default is the 1900 system.

## Caveats & Boundaries

- **No formula evaluation or recalculation**: `cell.value` always reads the cached value from the file; pair with `@ooxml-inspector/formula` for AST parsing or reference shifting.
- **No XF inheritance or dynamic style overlay**: `cell.style()` resolves the single `cellXfs` record for that coordinate without applying `cellStyleXfs` inheritance, conditional formatting, or table styles. `numFmt.formatCode` checks explicit definitions and the universal OOXML built-in table only, independent of host locale.
- **Standard vs. x14 rules**: `ws.dataValidations()` / `ws.conditionalFormattings()` (and the corresponding `FCell` helpers) cover both standard and standalone `x14` rules, discriminated by `source: 'standard' | 'x14'`. Sparklines live under `ws.parts.worksheet.extLst`.
- For **chart theme overrides**, pass an ordinary chart or ChartEx from this workbook to `wb.parts.chartThemeOverride(chart)`. The method reads the override without merging it with the workbook theme. It returns `undefined` if the chart has no override relationship.
- The five **SmartArt** methods on `ws.parts` and `cs.parts` follow all compatibility branches of the main drawing in declaration order, including repeated references. `diagramDrawings()` reads the saved drawing cache without computing a layout. Header and footer drawings are excluded.
- **MCE branch folding**: `drawingObjects()` returns only the effective branch matched by supported namespaces. Inspect `ws.parts.drawing()?.anchors` or `ws.parts.charts()` / `chartExs()` to examine all raw `mc:Choice` and `mc:Fallback` branches.
- **Omitted vs. explicit values**: Omitted optional attributes remain `undefined` in Part Models. Use `declaredStyle()` instead of `style()` when checking whether a cell, row, or column explicitly declares a style index.

## Error Handling

Malformed structures, broken references, and invalid coordinates fail fast with typed errors:

- **`XlsxError`** (`code: XlsxErrorCode`, `path?`, `cellRef?`, `cause?`): SpreadsheetML domain errors. `DrawingMlError` raised inside a drawing host is wrapped as `XlsxError('INVALID_DRAWING', { cause })`; shared-formula expansion syntax errors are wrapped as `XlsxError('INVALID_FORMULA', { cause })`.
- **`DrawingMlError`** (re-exported here, `code: 'INVALID_THEME' | 'INVALID_DRAWING' | 'INVALID_CHART'`, `path?`): Thrown directly by SmartArt methods (`parts.diagram*()`) and theme and chart entry points (`theme()`, `charts()`/`chartExs()`, `chartDrawing()`, `chartStyle()`, `chartColorStyle()`, `chartThemeOverride()`, `frame.chart()`/`chartEx()`, and theme-color resolution).
- **`OpcError`** (from `@ooxml-inspector/opc`): Corrupt ZIP archives, `maxUncompressedBytes` exceeded, path traversal, or invalid `docProps/core.xml`.
- **`XmlError`** (from `@ooxml-inspector/xml`): Malformed XML syntax or invalid UTF-8.

Each Part records tolerated non-standard declarations as `PartDiagnostic` entries in its `diagnostics` array. `wb.diagnostics()` returns all OPC relationship diagnostics from `wb.rawPackage.diagnostics()` in archive order, including declarations skipped for a missing or empty `Id` or `Target`. Diagnostics from cached Parts follow in first-load order. This call does not load additional Parts.

```ts
import { DrawingMlError, openWorkbook, XlsxError } from '@ooxml-inspector/xlsx';

try {
    const wb = openWorkbook(bytes, { maxUncompressedBytes: 50 * 1024 * 1024 });
    console.log(wb.worksheetAt(0)?.cell('A1').value);
} catch (err) {
    if (err instanceof XlsxError || err instanceof DrawingMlError) {
        console.error(err.code, err.path, err.message);
    }
}
```

## License

MIT
