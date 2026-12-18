# ooxml-inspector

English | [中文](./README.zh-CN.md)

Read-only OOXML inspection library in pure TypeScript that delivers both high-level semantics and lossless low-level OOXML fidelity, built for programmatic reading, unit tests, evaluation pipelines, and verifying exported Office files (supports `.xlsx` workbooks and `.pptx` presentations, slides, notes slides, layouts, masters, themes, and charts).

## Core Characteristics

- **High-level semantics without losing low-level fidelity (Facade · Part Model · XML Tree)**: Inspect any file at the exact level of detail your task needs:
  - **Facade**: High-level semantic views for everyday queries (worksheets, sparse cell lookup, cross-part value resolution).
  - **Part Model**: Streamed 1:1 faithful OOXML plain-data models preserving exact tag/attribute names and omitted (`undefined`) states without folding details or inventing defaults.
  - **XML Tree**: Lazy cached Part-level namespace-aware `XmlDocument` / `XmlNode` (`xmlDocument()`) plus `wb.rawPackage` for arbitrary OPC parts, keeping unmodeled blocks, `<mc:AlternateContent>`, and sub-element extensions directly inspectable with zero tree cost when unused.
- **Read-only by design**: Focuses on accurate reading and inspection. It does not write or repack files, evaluate formulas, or render layouts, keeping models lightweight and side-effect free.
- **Pure TypeScript, zero native bindings**: Depends only on lightweight pure-JS libraries (`saxes` and `fflate`), running in Node.js 20+, Bun, and modern browsers without .NET or native toolchains.
- **Standards-strict layering**: Each package owns a single ECMA-376 or W3C specification boundary (`@ooxml-inspector/xml` → `@ooxml-inspector/opc` → `@ooxml-inspector/drawingml` → `@ooxml-inspector/xlsx` / `@ooxml-inspector/pptx`), verified against ECMA-376 clauses and real Microsoft Excel / PowerPoint fixtures.

## Quick Start

Install the top-level entry package `ooxml-inspector` (or `@ooxml-inspector/xlsx` directly if you only inspect `.xlsx` files) without manually wiring OPC or XML layers:

```bash
pnpm add ooxml-inspector
```

### Three Inspection Levels (Facade → Part Model → XML Tree)

| Level | When to Use | Entry Point & Guarantees |
| --- | --- | --- |
| **Facade** (`F*` Semantics) | Look up tabs, worksheets, chartsheets, active tab, defined names, styles, tables, ranges, cell values, formulas, hyperlinks, data validation and conditional formatting (standard and x14), comments, drawing objects, rows, columns, and merged ranges | `FWorkbook`, `FWorksheet`, `FChartsheet`, `FSheet`, `FRange`, `FCell`, `FRow`, `FCol`, `FFormula`, `FDrawingObject`, `FDeclaredStyle`, `FStyle`, `FNamedStyle`, `FDifferentialStyle`, `FNumberFormat`, `FFont`, `FFill`, `FBorder`, `FAlignment`, `FProtection`, `FStyleColor`, `FHyperlink`, `FDataValidation`, `FConditionalFormatting`, `FConditionalFormattingRule`, `FComment`, `FThreadedComment`; case-insensitive lookups, sparse coordinate lookup, MCE branch folding, and cross-part semantic resolution |
| **Part Model** (1:1 OOXML) | Inspect features not wrapped by Facade, verify exact OOXML attributes (styles, themes, drawings, charts, rich text runs, frozen panes, filters, conditional formatting, tables, comments, threaded comments, metadata, calcChain, docProps, external links, chartsheets, etc.), or read Part-level `extLst` extensions | `wb.parts.*`, `ws.parts.*`, `cs.parts.*`, and element-level `.partModel`; 1:1 OOXML names with omitted attributes kept as `undefined`, plus typed / `XmlNode` Part-level `extLst` |
| **XML Tree** (On-Demand Tree) | Inspect unmodeled elements, `<mc:AlternateContent>`, sub-element extensions, or arbitrary package parts | Lazy cached Part-level `XmlDocument` / `XmlNode` via `xmlDocument()`, plus direct OPC access via `wb.rawPackage` |

### 1. Facade: Inspect Cells, Formulas, and Layout

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(exportedBytes);
const ws = wb.worksheet('Summary');

if (ws) {
    const cell = ws.cell('C2');
    console.log(cell.valueType, cell.value, cell.formula()?.text, cell.hyperlink()?.target, cell.comment()?.text);

    console.log(
        cell.style()?.font?.name,
        cell.style()?.numFmt.formatCode,
        cell.style()?.namedStyle?.name,
        cell.declaredStyle()?.index,
        ws.row(2).declaredStyle()?.index,
        ws.col('C').declaredStyle()?.index,
    );
    console.log(ws.dimension()?.ref, ws.usedRange()?.ref);
    console.log(ws.col('A').width, ws.row(2).height, ws.mergedRanges().map((m) => m.ref));
    console.log(ws.range('A1:C3').values());
}

// Workbook-level lookups (case-insensitive)
console.log(wb.tabs.map((t) => [t.tabIndex, t.kind, t.name]));
console.log(wb.activeSheet()?.name, wb.definedName('TaxRate')?.text, wb.table('SalesTable')?.table.ref);
```

### 2. Part Model: Inspect Styles, Sheet Features, Tables, and Comments

```ts
import { openWorkbook } from 'ooxml-inspector';
import { richTextToPlainText } from 'ooxml-inspector/xlsx';

const wb = openWorkbook(exportedBytes);
const ws = wb.worksheet('Summary');

if (ws) {
    // Styles are loaded on demand via wb.parts: resolve cell.partModel.s through cellXfs and fonts
    const styles = wb.parts.styles();
    const s = ws.cell('A1').partModel?.s;
    const xf = s !== undefined ? styles?.cellXfs[s] : undefined;
    const font = xf?.fontId !== undefined ? styles?.fonts[xf.fontId] : undefined;
    console.log(xf?.numFmtId, font?.name, font?.sz, font?.b);

    // Frozen panes, auto-filters, tables, and comments via ws.parts (preserving rich text runs)
    console.log(ws.parts.worksheet.sheetViews[0]?.pane?.state, ws.parts.worksheet.autoFilter?.ref);
    console.log(ws.parts.tables().map((t) => [t.displayName, t.ref]));
    console.log(
        ws.parts.comments()?.commentList.map((c) => [c.ref, richTextToPlainText(c.text)]),
    );
}

console.log(wb.parts.workbook.definedNames.map((dn) => [dn.name, dn.text]));
```

### 3. XML Tree & OPC: Inspect Unmodeled Blocks, Extensions, and Raw Parts

```ts
import { openWorkbook } from 'ooxml-inspector';
import { XlsxError } from 'ooxml-inspector/xlsx';

try {
    const wb = openWorkbook(exportedBytes);
    const ws = wb.worksheet('Summary');

    // Lazy Part-level XmlDocument
    console.log(ws?.xmlDocument().findFirst('extLst')?.rawStr());

    // Direct access to any OPC part in the archive
    console.log(wb.rawPackage.part('/customXml/item1.xml')?.contentType);
} catch (err) {
    if (err instanceof XlsxError) {
        console.error(err.code, err.path, err.message);
    }
}
```

See [`ooxml-inspector`](./packages/ooxml-inspector/README.md), [`@ooxml-inspector/xlsx`](./packages/xlsx/README.md), and [`@ooxml-inspector/pptx`](./packages/pptx/README.md) for full export and API overviews.

## Comparison with Existing Tools

- **vs. general read/write spreadsheet libraries (`openpyxl`, `SheetJS`, `exceljs`, `calamine`, etc.)**:
  - Read/write libraries optimize for business data access and editing, often discarding or folding low-level XML facts such as cell `cm`/`vm` attributes, `<f t>` / `@ref`, cached empty formula strings (`t="str"` + `<v/>`) vs. uncached formulas, `row/@customHeight`, `x14` extensions, or `<mc:AlternateContent>` branches.
  - Features that a library has not yet implemented (such as pivot tables, sparklines, or custom extension blocks) cannot be inspected through its API, forcing tests to fall back to ad-hoc ZIP + XML scripts. `ooxml-inspector` keeps a direct inspection path open through **Part Model**, lazy **XML Tree (`xmlDocument()`)**, and `wb.rawPackage`.
- **vs. ad-hoc ZIP extraction + regex / raw XML scripts**: Hand-written scripts are brittle against attribute ordering, namespace prefixes, Transitional vs. Strict OOXML namespaces, and relative `.rels` target resolution.
- **vs. `.NET OpenXmlValidator`**: Tightly coupled to the .NET runtime and inconvenient to embed directly in TypeScript/Node test suites and evaluation runners.

## Packages

Install the top-level entry `ooxml-inspector`, or `@ooxml-inspector/xlsx` / `@ooxml-inspector/pptx` directly. Lower-level packages are also published independently for direct OPC, XML, or SpreadsheetML formula inspection.

| Layer | Package | Responsibility |
| --- | --- | --- |
| Aggregate | [`ooxml-inspector`](./packages/ooxml-inspector/README.md) | Top-level entry package (supports `.xlsx` and `.pptx`; `.docx` not yet supported) |
| Format | [`@ooxml-inspector/xlsx`](./packages/xlsx/README.md) | Single-entry `.xlsx` / `.xlsm` / `.xltx` inspector (`openWorkbook`) with Facade, streamed Part Model, and lazy Part-level XML Tree |
| Format | [`@ooxml-inspector/pptx`](./packages/pptx/README.md) | Single-entry `.pptx` / `.pptm` / `.potx` inspector (`openPresentation`, `FPresentation`, `FSlide`, `FSlideObject`, `NotesSlidePart`, `NotesMasterPart`, `HandoutMasterPart`, `SlideLayoutPart`, `SlideMasterPart`, `ThemePart`, `slide.parts.charts()`, and `slide.parts.chartExs()`) with Facade, streamed Part Model, and lazy Part-level XML Tree |
| Shared (Internal) | [`@ooxml-inspector/drawingml`](./packages/drawingml/README.md) | Internal shared DrawingML (`a:` theme/color/shape/text + `c:` chart + `cs:` chart style/color + `cx:` ChartEx) streaming parser for format packages |
| Foundation | [`@ooxml-inspector/formula`](./packages/formula/README.md) | Zero-dependency SpreadsheetML formula package: lossless A1 lexer (`tokenizeFormula`), read-only AST parser (`parseFormula`), and lossless reference shifter (`shiftFormula`) |
| Foundation | [`@ooxml-inspector/opc`](./packages/opc/README.md) | Pure ECMA-376 Part 2 OPC container: ZIP unpacking, Part paths, faithful `[Content_Types].xml`, `*.rels`, and `docProps/core.xml` models with lazy `xmlDocument()` |
| Foundation | [`@ooxml-inspector/xml`](./packages/xml/README.md) | Pure W3C XML 1.0 + Namespaces streaming pull cursor (`readXml` / `XmlReader`) and on-demand tree (`XmlDocument`, `XmlNode`) |

## Development

```bash
pnpm install
pnpm check       # Biome lint & format check
pnpm build       # Build all workspace packages
pnpm typecheck   # TypeScript type checking
pnpm test        # Unit tests + real Excel / PowerPoint fixture integration tests
```

## Documentation

- Domain glossary: [CONTEXT.md](./CONTEXT.md)
- Architecture overview: [docs/design/architecture.md](./docs/design/architecture.md)
- Module designs: [xml.md](./docs/design/xml.md) · [opc.md](./docs/design/opc.md) · [formula.md](./docs/design/formula.md) · [drawingml.md](./docs/design/drawingml.md) · [xlsx/README.md](./docs/design/xlsx/README.md) · [xlsx/facade.md](./docs/design/xlsx/facade.md) · [xlsx/formulas.md](./docs/design/xlsx/formulas.md) · [xlsx/drawing.md](./docs/design/xlsx/drawing.md) · [xlsx/styles.md](./docs/design/xlsx/styles.md) · [pptx/README.md](./docs/design/pptx/README.md) · [pptx/facade.md](./docs/design/pptx/facade.md)
- ECMA-376 & real Excel empirical notes: `docs/research/`
- Contributor & agent guidelines: [AGENTS.md](./AGENTS.md)

## License

[MIT](./LICENSE)
