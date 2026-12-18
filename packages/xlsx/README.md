# @ooxml-inspector/xlsx

English | [中文](./README.zh-CN.md)

Read-only SpreadsheetML (`.xlsx` / `.xlsm` / `.xltx`) inspector in pure TypeScript that delivers both high-level semantics and lossless low-level OOXML fidelity. Composes `@ooxml-inspector/opc`, `@ooxml-inspector/xml`, `@ooxml-inspector/formula`, and `@ooxml-inspector/drawingml` behind a single `openWorkbook` entry point.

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
    // 1. Facade: inspect cells, resolved values, formulas, ranges, and cross-part links/comments
    const cell = ws.cell('C1');
    console.log(cell.ref, cell.formula()?.text, cell.valueType, cell.value);
    const style = cell.style();
    console.log(style?.font?.name, style?.font?.bold, style?.font?.color?.rgb);
    console.log(style?.fill?.patternType, style?.fill?.fgColor?.rgb);
    console.log(style?.border?.bottom?.hasLine, style?.border?.bottom?.color?.rgb);
    console.log(style?.numFmt.id, style?.numFmt.formatCode);

    // 2. Part Model: unwrapped features or exact OOXML attributes via ws.parts / .partModel
    const frozenPane = ws.parts.worksheet.sheetViews[0]?.pane;
    const xf = cell.declaredStyle()?.partModel;
    console.log(frozenPane?.state, xf?.numFmtId);

    // 3. XML Tree: inspect <mc:AlternateContent>
    console.log(ws.xmlDocument().findFirst('AlternateContent')?.rawStr());
}

// 4. OPC: follow workbook relationships to pivot cache definitions
const book = wb.parts.workbook;
for (const { cacheId, rId } of book.pivotCaches) {
    console.log(cacheId, book.rawPart.resolveRel(rId)?.path);
}
```

## Three Inspection Levels (Facade → Part Model → XML Tree)

Start at the highest level that answers your question and drop down only when you need exact OOXML attributes or unmodeled parts:

| Level | When to Use | Entry Point & Guarantees |
| --- | --- | --- |
| **Facade** (`F*` Semantics) | Look up tabs, worksheets, chartsheets, active tab, defined names, styles, tables, ranges, cell values, formulas, hyperlinks, data validation and conditional formatting (standard and x14), comments, drawing objects, rows, columns, and merged ranges | `FWorkbook`, `FWorksheet`, `FChartsheet`, `FSheet`, `FRange`, `FCell`, `FRow`, `FCol`, `FFormula`, `FDrawingObject` (`FDrawingShape`, `FDrawingPicture`, `FDrawingConnector`, `FDrawingGroupShape`, `FDrawingGraphicFrame`, `FDrawingContentPart`), `FDeclaredStyle`, `FStyle`, `FNamedStyle`, `FDifferentialStyle`, `FNumberFormat`, `FFont`, `FFill`, `FBorder`, `FAlignment`, `FProtection`, `FStyleColor`, `FHyperlink`, `FDataValidation`, `FConditionalFormatting`, `FConditionalFormattingRule`, `FComment`, `FThreadedComment`; case-insensitive lookups, sparse coordinate lookup, MCE branch folding, and cross-part semantic resolution |
| **Part Model** (1:1 OOXML) | Inspect features not wrapped by Facade, verify exact OOXML attributes (styles, themes, drawings, charts, rich text runs, custom views, frozen panes, what-if scenarios, filters, data consolidation, conditional formatting, data validation, tables, comments, threaded comments, metadata, calcChain, docProps, file sharing settings, external links, chartsheets, etc.), or read `extLst` extensions | `wb.parts.*`, `ws.parts.*`, `cs.parts.*`, and element-level `.partModel`; streamed plain-data objects mapped 1:1 to OOXML tags and attributes, with omitted attributes kept as `undefined` and `extLst` exposed as typed branches or `XmlNode` fallbacks |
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
  - `defaultStyle()` reads the default cell format (`cellXfs[0]`), which can differ from the Normal named style. A missing style sheet or default record returns `undefined`.
  - `namedStyles()` lists declarations in file order, including hidden and unnamed entries. `namedStyle(name)` matches the stored name case-insensitively. `normalStyle()` finds the Normal declaration by built-in ID 0. Both `namedStyle(name)` and `normalStyle()` return `undefined` for no match and raise `INVALID_STYLES` for multiple matches.
  - Part Model & XML/OPC drill-down: `parts` (`WorkbookParts`: `workbook`, `connections()`, `sharedStrings()`, `styles()`, `theme()`, `chartStyle(chart)`, `chartColorStyle(chart)`, `metadata()`, `calcChain()`, `coreProperties()`, `extendedProperties()`, `customProperties()`, `externalLinks()`, `pivotCacheDefinition(cacheId)`, `pivotCacheDefinitions()`, `pivotCacheRecords(cacheId)`, `slicerCaches()`, `persons()`), `xmlDocument()`, `rawPart`, `rawPackage`.
- **`FWorksheet`** (`kind: 'worksheet'`, `tabIndex`)
  - Metadata and bounds: `name`, `sheetId`, `state`, `path`, `dimension()`, `usedRange()`, `mergedRanges()`.
  - Coordinates, ranges, and sparse iteration: `cell(ref | row, col)`, `range(ref | r1, c1, r2, c2)`, `iterCells()`, `row(n)`, `col(index | letter)` (invalid coordinates throw `XlsxError('INVALID_CELL_REF')`).
  - Sheet-level entity lookups: `tables()`, `table(name)`, `hyperlinks()`, `dataValidations()`, `conditionalFormattings()`, `comments()`, `threadedComments()`, `drawingObjects()`, `shapes()`, `pictures()`.
  - Drill-down: `parts` (`WorksheetParts`: `worksheet`, `tables()`, `queryTables()`, `formControlProperties(rId?)`, `pivotTables()`, `comments()`, `threadedComments()`, `slicers()`, `drawing()`, `charts()`, `chartExs()`), `xmlDocument()`, `rawPart`.
- **`FRow` / `FCol`**
  - Valid coordinates always return a handle. Check `exists` for a row or column declaration and read `partModel` for the original record.
  - `ws.row(2).height`, `ws.col('B').width`, and each handle’s `hidden` property return `undefined` when omitted.
- **`FStyle`**
  - `wb.defaultStyle()` reads the workbook default. `cell.style()` reads the base style at a coordinate. An existing cell record wins even when empty. For a missing cell, check a row with `customFormat` enabled, then the last covering column. An omitted index or no matching record selects XF 0.
  - `index` and `partModel` expose the selected XF. `namedStyle` returns its associated named style. Omitted font, fill, and border IDs select the first entry or return `undefined` for an empty collection. `numFmt` always returns an `FNumberFormat`. Its `id` defaults to 0. Alignment and protection retain omissions.
  - A missing implicit default XF returns `undefined`. Broken explicit references raise `INVALID_STYLES` on access. XF inheritance, conditional formatting, and table styles are outside this query. Inspect custom table and PivotTable styles through `wb.parts.styles()?.tableStyles`.
- **`FDeclaredStyle`**
  - `cell.declaredStyle()`, `ws.row(2).declaredStyle()`, and `ws.col('B').declaredStyle()` follow only the explicit XF reference on that cell, row, or column. An omitted index returns `undefined`. An explicit zero selects the first record.
  - `index` and `partModel` expose the index and raw XF. `namedStyle` follows an explicit named style reference. Omitted component references stay `undefined`, including `numFmt` when the XF omits `numFmtId`.
  - Missing XFs and invalid component indices raise `INVALID_STYLES` when the affected record or component is accessed.
- **`FNamedStyle`**
  - `partModel` holds the declaration, including its revision UID and extensions. `xf` refers to `cellStyleXfs[xfId]`. Font, fill, border, number format, alignment, and protection preserve omissions in that definition. Local overrides can make `cell.style()?.numFmt.id` differ from `cell.style()?.namedStyle?.numFmt?.id`.
  - If a declaration points outside `cellStyleXfs`, `namedStyles()`, `namedStyle(name)`, and `normalStyle()` still return it. Reading `xf` or a property that depends on it raises `INVALID_STYLES`.
  - On cells, rows, and columns, `declaredStyle()?.namedStyle` follows only an explicit `xfId`. For an omitted `xfId`, `FStyle.namedStyle` uses index 0, which can refer to a custom style. No matching declaration returns `undefined`. An invalid explicit index or multiple declarations for the same index raise `INVALID_STYLES` on lookup.
- **`FDifferentialStyle`**: Differential format (`dxf`) resolved lazily by `rule.style()` from `styles.dxfs[dxfId]` or an inline `x14:dxf`. Reuses `FFont`, `FFill`, `FBorder`, `FAlignment`, `FProtection`, and wraps inline `numFmt` directly; omitted components stay `undefined`. Inline `x14:dxf` colors resolve even when `xl/styles.xml` is omitted.
- **`FFont` / `FStyleColor`**
  - `style.font` exposes `name`, `size` (points), `bold`, `italic`, `underline`, `strike`, `vertAlign`, `scheme`, and `color`. Omitted properties stay `undefined`. `partModel` references the original `Font`.
  - `font.color?.rgb` returns six uppercase RGB digits after applying `tint`, for example `FF0000`. The base color comes from the RGB channels of an ARGB value, the embedded theme, or the indexed palette. Inspect `font.color?.partModel` for the original `StyleColor`, including eight-digit ARGB and theme references.
  - Automatic colors, system indices 64/65, conflicting sources, and unavailable base colors yield `undefined`. Reading `rgb` with an out-of-range theme or palette index raises `INVALID_STYLES`. Fill and border colors also use `FStyleColor`.
- **`FFill`**
  - Pattern fills expose `patternType`, `fgColor`, and `bgColor` directly. For a solid fill, read `fill.fgColor?.rgb`. For a gradient, `fill.gradient` (`FGradientFill`) lists its `stops` in file order. Each `FGradientStop` exposes `position` and `color`.
- **`FBorder`**
  - Each declared side, such as `border.bottom`, returns an `FBorderSide` with `style` and `color`. Its `hasLine` is `true` only for an explicit line style other than `none`. An empty side has `hasLine: false`. An omitted side is `undefined`.
- **`FAlignment` / `FProtection`**
  - `style.alignment` preserves the numeric codes for `textRotation` and `readingOrder`. `style.protection` reports the declared `locked` and `hidden` flags without determining whether the cell is editable.
  - An omitted element returns `undefined`. An empty element returns a facade with `undefined` attributes. Explicit `0` and `false` values are preserved. Use `partModel` to access the XF’s original `CellAlignment` or `CellProtection`.
- **`FNumberFormat`**
  - `id` is the number format ID. `partModel` returns the matching `NumFmt` or `undefined` if the workbook omits the definition.
  - `formatCode` uses an explicit definition first, then the OOXML built-ins common to all languages. For example, ID 2 yields `0.00` and ID 14 yields `mm-dd-yy`. IDs outside that table, such as 27, yield `undefined` without a definition. This lookup ignores host locale settings and does not render display text.
  - Duplicate definitions for the same ID leave `id` readable. Accessing `partModel` or `formatCode` for that ID raises `INVALID_STYLES`.
- **`FRange`**
  - Bounds: `worksheet`, `ref`, `startRow`, `startCol`, `endRow`, `endCol`, `rowCount`, `colCount`.
  - Reads and iteration: `values()`, `cells()`, `iterCells()` (sparse), `iterRows()`, `iterCols()`, `contains(ref | row, col)`.
- **`FCell`**
  - Identity and values: `worksheet`, `ref`, `row`, `col`, `exists`, `partModel`, `value`, `valueType`, `richText`.
  - Formula lookup: `formula()` returns `FFormula | undefined` (`type`, `text`, `range`, `isMaster`, `masterRef`, `si`, `isDynamic`, `partModel`, `masterPartModel`). Shared formula (`si`) dependent cells expand relative references automatically (using modulo grid wrap-around matching Excel XML loading); array and data table non-master cells (including missing `<c>` records inside `ref`) resolve back to their master declaration; dynamic arrays dereference `cm` through `xl/metadata.xml` on demand. Invalid shared groups or unparseable shared master formulas during expansion raise `INVALID_FORMULA` (wrapping `FormulaError` as `cause`), and dangling `cm` metadata references raise `INVALID_METADATA`.
  - For formula cells, `value` reads the stored result without recalculating. Check `ws.parts.worksheet.sheetCalcPr` for the worksheet’s recalculation request.
  - Reverse lookups: `mergedRange()`, `hyperlink()`, `comment()`, `threadedComments()`, `table()`, `dataValidations()`, `conditionalFormattings()`. `dataValidations()` returns the matching objects from `ws.dataValidations()` even for missing cells. `cell.conditionalFormattings()` reuses matching blocks even for missing cells.
- **`FHyperlink` / `FComment` / `FThreadedComment` / `FThreadedCommentMention`**: Semantic entity views with cross-part dereferencing and `.partModel` drill-down. For hyperlinks, `partModel` keeps the revision UID separate from the relationship ID.
- **`FDataValidation`**: Returned by `ws.dataValidations()` (standard rules followed by rules from each root x14 extension in document order) and reused by `cell.dataValidations()`. Preserves `sqref`, `uid`, `formula1`, `formula2`, and `list` text, exposes parsed `ranges` (`FRange[]`), applies ECMA-376 / MS-XLSX defaults without inverting `showDropDown`, and narrows `partModel` (`DataValidation` vs `X14DataValidation`) via `source: 'standard' | 'x14'`.
- **`FConditionalFormatting` / `FConditionalFormattingRule`**: Returned by `ws.conditionalFormattings()` in document order (standard blocks first, then root x14 blocks with independent rules) and reused by `cell.conditionalFormattings()`. Preserves `sqref`, parsed `ranges` (`FRange[]`, empty when `sqref` is omitted), and `formulas`, applies ECMA-376 / MS-XLSX defaults (`aboveAverage: true`; `pivot` / `stopIfTrue` / `percent` / `bottom` / `equalAverage: false`), pairs GUID-matched supplementary x14 rules onto standard rules’ `x14Extension`, resolves differential styles lazily via `rule.style()`, and narrows `partModel` via `source: 'standard' | 'x14'`.
- **`FDrawingObject`** (`FDrawingShape` / `FDrawingPicture` / `FDrawingConnector` / `FDrawingGroupShape` / `FDrawingGraphicFrame` / `FDrawingContentPart`): Returned in document order by `ws.drawingObjects()` and `cs.drawingObjects()` after folding anchor-level and object-level `<mc:AlternateContent>` branches (including ChartEx `cx1`/`cx2`, slicers, and `a14`), preserving group nesting (`FDrawingGroupShape.children()`). Top-level objects carry `anchor: FDrawingAnchor` (0-based markers with ECMA-376 defaults for `editAs` and `clientData`); group children have `anchor: undefined`. Shapes expose `text()` and `isTextBox`; pictures dereference `imagePart()` / `imageLink()`; graphic frames dereference `chart()` / `chartEx()` (reusing workbook chart caches); content parts dereference `targetPart()`. `shapes()` and `pictures()` return direct top-level subsets without flattening groups.
- **`FChartsheet`** (`kind: 'chartsheet'`, `tabIndex`)
  - Metadata, drawing objects, and drill-down: `name`, `sheetId`, `state`, `path`, `drawingObjects()`, `shapes()`, `pictures()`, `parts` (`ChartsheetParts`: `chartsheet`, `drawing()`, `charts()`, `chartExs()`), `xmlDocument()`, `rawPart`.
- **`FSheet`**: Discriminated union `FWorksheet | FChartsheet` (`sheet.kind === 'worksheet' | 'chartsheet'`).
- **`resolveCellValue(cell, sharedStrings?, partPath?)`**: Standalone semantic value resolver for any Part Model `Cell`.
- **`richTextToPlainText(richText)`**: Extracts plain text from a `RichText` value (excluding `<rPh>` phonetic runs).
- **`drawingTextBodyToPlainText(textBody)`**: Extracts plain text from a DrawingML `DrawingTextBody`. List styles are available separately on `textBody.lstStyle`.

### Part Model (1:1 OOXML Models)

Every Part model extends `XmlPartModel` (`path`, `rawPart`, and lazy cached `xmlDocument()`). Related parts are streamed on demand only when requested:

| OOXML Part | Accessor | Model Type |
| --- | --- | --- |
| `xl/workbook.xml` | `wb.parts.workbook` | `WorkbookPart` |
| `xl/sharedStrings.xml` | `wb.parts.sharedStrings()` | `SharedStringsPart` |
| `xl/styles.xml` | `wb.parts.styles()` | `StylesPart` |
| `xl/worksheets/sheet*.xml` | `ws.parts.worksheet` | `WorksheetPart` |
| `xl/tables/table*.xml` | `ws.parts.tables()` | `TablePart` |
| `xl/queryTables/queryTable*.xml` | `ws.parts.queryTables()` | `QueryTablePart` |
| `xl/pivotTables/pivotTable*.xml` | `ws.parts.pivotTables()` | `PivotTablePart` |
| `xl/comments*.xml` | `ws.parts.comments()` | `CommentsPart` |
| `xl/metadata.xml` | `wb.parts.metadata()` | `MetadataPart` |
| `xl/calcChain.xml` | `wb.parts.calcChain()` | `CalcChainPart` |
| `xl/connections.xml` | `wb.parts.connections()` | `ConnectionsPart` |
| `docProps/core.xml` | `wb.parts.coreProperties()` | `CoreProperties` |
| `docProps/app.xml` | `wb.parts.extendedProperties()` | `ExtendedPropertiesPart` |
| `docProps/custom.xml` | `wb.parts.customProperties()` | `CustomPropertiesPart` |
| `xl/externalLinks/externalLink*.xml` | `wb.parts.externalLinks()` | `ExternalLinkPart` |
| `xl/pivotCache/pivotCacheDefinition*.xml` | `wb.parts.pivotCacheDefinition(cacheId)` or `wb.parts.pivotCacheDefinitions()` | `PivotCacheDefinitionPart` |
| `xl/pivotCache/pivotCacheRecords*.xml` | `wb.parts.pivotCacheRecords(cacheId)` | `PivotCacheRecordsPart` |
| `xl/slicerCaches/slicerCache*.xml` | `wb.parts.slicerCaches()` | `SlicerCacheDefinitionPart` |
| `xl/chartsheets/sheet*.xml` | `cs.parts.chartsheet` | `ChartsheetPart` |
| `xl/threadedComments/threadedComment*.xml` | `ws.parts.threadedComments()` | `ThreadedCommentsPart` |
| `xl/persons/person.xml` | `wb.parts.persons()` | `PersonsPart` |
| `xl/theme/theme*.xml` | `wb.parts.theme()` | `ThemePart` |
| `xl/ctrlProps/ctrlProp*.xml` | `ws.parts.formControlProperties(rId)` or `ws.parts.formControlProperties()` | `FormControlPropertiesPart` |
| `xl/slicers/slicer*.xml` | `ws.parts.slicers()` | `SlicersPart` |
| `xl/drawings/drawing*.xml` | `ws.parts.drawing()`, `cs.parts.drawing()` | `DrawingPart` |
| `xl/charts/chart*.xml` | `ws.parts.charts()`, `cs.parts.charts()` | `ChartPart` |
| `xl/charts/chartEx*.xml` | `ws.parts.chartExs()`, `cs.parts.chartExs()` | `ChartExPart` |
| `xl/charts/style*.xml` | `wb.parts.chartStyle(chart)` | `ChartStylePart` |
| `xl/charts/colors*.xml` | `wb.parts.chartColorStyle(chart)` | `ChartColorStylePart` |

Sub-element interfaces and enum types match ECMA-376 (and `[MS-XLSX]` for threaded comments, persons, dynamic arrays, form control properties, PivotTable extensions, calculation features, workbook property and compatibility version extensions, x14 sparklines, data validations, conditional formatting (data bars, color scales, icon sets, and inline differential formats), slicer references, views, and caches, and slicer and timeline styles, and `[MS-ODRAWXML]` for ChartEx, chart styles, and chart colors) element and attribute names and are exported from this package. Part Models with `<extLst>` expose modeled extensions as strongly typed discriminated union branches (e.g., `DynamicArrayPropertiesExtension` in `MetadataPart`) and preserve unknown extensions losslessly as `UnknownExtension` (`{ type: 'unknown', uri, node: XmlNode }`). Look for `slicerCaches` in `wb.parts.workbook.extLst` and `slicerList` in `ws.parts.worksheet.extLst` to inspect slicer references. Refer to the bundled TypeScript declarations (`.d.ts`) or IDE autocomplete for exact fields.

The `[MS-XLSX]` extension `dataSourceClean` in `PivotCacheDefinitionPart.extLst` records the synchronization flag at save time. The cache can still contain stale records when the flag is true.

`parts.drawing()?.anchors` lists direct anchors and top-level `mc:AlternateContent` entries in file order, preserving choices (both raw `requires` prefixes and resolved `requiresNamespaces` URIs) and fallback entries. For entries with `type` set to `alternateContent`, inspect each branch’s `anchors`; direct anchors expose `object`, which can also contain object-level `mc:AlternateContent` branches. `parts.charts()` reads standard charts and `parts.chartExs()` reads extended charts. Both follow anchor and branch order and preserve duplicate references. On a graphic frame, `graphic.slicers` lists slicer view references in document order. Pass either kind of chart to `wb.parts.chartStyle(chart)` to read its style or to `wb.parts.chartColorStyle(chart)` to read its palette. Each method returns `undefined` if the corresponding relationship is absent.

### Error Handling

- `XlsxError` (with `code: XlsxErrorCode` and optional `path`/`cellRef`): Thrown on missing or malformed workbook (including passing an `FSheet` from another `FWorkbook` to `definedName()`/`definedNames()`), worksheet, chartsheet, slicer views and caches, drawing (including DrawingML object lock, connector endpoint, shape geometry, text, fill, and effect validation errors inside `ws.parts.drawing()` / `cs.parts.drawing()`, wrapped as `INVALID_DRAWING` with the original `DrawingMlError` as `cause`, as well as broken image or internal target relationships on `FDrawingPicture.imagePart()`, `FDrawingPicture.imageLink()`, and `FDrawingContentPart.targetPart()`; omitted optional `embed` / `link` declarations return `undefined`), formula (invalid shared formula groups, or shared-formula expansion syntax errors wrapped with the original `FormulaError` as `cause`, both as `INVALID_FORMULA`), shared strings, styles, table, form control properties, connection, query table, pivot table, comments, threaded comments, persons, metadata, calcChain, extended/custom properties, external links, pivot cache definitions and records, cell reference, or cell value structures.
- `DrawingMlError` (re-exported from `@ooxml-inspector/drawingml`, with `code: 'INVALID_THEME' | 'INVALID_DRAWING' | 'INVALID_CHART'`): Thrown directly by `wb.parts.theme()`, including theme lookups through `FStyleColor.rgb` (`INVALID_THEME`), and by `parts.charts()`, `parts.chartExs()`, `FDrawingGraphicFrame.chart()`, `FDrawingGraphicFrame.chartEx()` (omitted `chartRId` / `chartExRId` returns `undefined`), `wb.parts.chartStyle(chart)`, or `wb.parts.chartColorStyle(chart)` (`INVALID_CHART`) on malformed theme/chart structures or broken chart relationships. (`docProps/core.xml` errors throw `OpcError` from `@ooxml-inspector/opc`; syntactically malformed XML throws `XmlError` from `@ooxml-inspector/xml`.)

## License

MIT
