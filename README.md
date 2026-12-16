# ooxml-inspector

English | [中文](./README.zh-CN.md)

Read-only OOXML inspection library in pure TypeScript, built for programmatic reading, unit testing, evaluation pipelines, and verifying exported Office files (currently supporting `.xlsx`).

## Core Characteristics

- **Read-only by design**: Focuses on accurate reading and inspection. It does not write or repack files, evaluate formulas, or render layouts, keeping models lightweight and side-effect free.
- **Three-level progressive inspection (Facade → Part → `rawXml()` / `rawPackage`)**: Use `Workbook` / `Sheet` Facade for common queries (sheets, cell values, rows, columns); drop down to streamed 1:1 faithful Part models when Facade does not wrap a feature or when you need exact OOXML attributes (omitted attributes remain `undefined`); use lazy cached Part-level `rawXml()` or `wb.rawPackage` for unmodeled features, `<extLst>` extensions, and custom parts without retaining a full XML tree in memory.
- **Pure TypeScript, zero native bindings**: Depends only on lightweight pure-JS libraries (`saxes` and `fflate`), running in Node.js 20+, Bun, and modern browsers without .NET or native toolchains.
- **Standards-strict layering**: Each package owns a single ECMA-376 or W3C specification boundary (`@ooxml-inspector/xml` → `@ooxml-inspector/opc` → `@ooxml-inspector/xlsx`), verified against ECMA-376 clauses and real Microsoft Excel fixtures.

## Quick Start

Install the top-level entry package `ooxml-inspector` (or `@ooxml-inspector/xlsx` directly if you only inspect `.xlsx` files) without manually wiring OPC or XML layers:

```bash
pnpm add ooxml-inspector
```

### Choosing the Right Layer

| Task | Entry Point | Guarantees |
| --- | --- | --- |
| Look up worksheets, cell values, formulas, rows, columns, and merged ranges | **Facade**: `Workbook`, `Sheet`, `resolveCellValue()` | Sparse coordinate lookup and cross-part semantic value resolution |
| Inspect features not wrapped by Facade, or verify exact OOXML attributes (styles, frozen panes, filters, conditional formatting, tables, comments, defined names, etc.) | **Faithful Part models**: `wb.part`, `sheet.part`, `wb.stylesPart()`, `sheet.tableParts()`, `sheet.commentsPart()` | 1:1 OOXML tag and attribute names; omitted optional attributes remain `undefined` |
| Inspect unmodeled elements, `<extLst>` extensions, or arbitrary package parts | **`rawXml()` and `wb.rawPackage`** | Lazy cached Part-level `XmlDocument` and direct OPC access to any package part |

### 1. Inspect Cells, Formulas, and Layout (Facade)

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(exportedBytes);
const sheet = wb.sheet('Summary');

if (sheet) {
    const cell = sheet.cell('C2');
    const val = sheet.cellValue('C2');
    console.log(cell?.t, cell?.s, cell?.f?.text, val?.valueType, val?.value, val?.hasCachedValue);

    console.log(sheet.dimension?.ref);
    console.log(sheet.col(1)?.width, sheet.row(2)?.ht, sheet.row(2)?.customHeight);
    console.log(sheet.mergeCells.map((m) => m.ref));
}
```

### 2. Inspect Styles, Sheet Features, Tables, and Comments (Faithful Part Models)

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(exportedBytes);
const sheet = wb.sheet('Summary');

if (sheet) {
    // Styles are loaded on demand: resolve cell.s through cellXfs and fonts
    const styles = wb.stylesPart();
    const cell = sheet.cell('A1');
    const xf = cell?.s !== undefined ? styles?.cellXfs[cell.s] : undefined;
    const font = xf?.fontId !== undefined ? styles?.fonts[xf.fontId] : undefined;
    console.log(xf?.numFmtId, font?.name, font?.sz, font?.b);

    // Frozen panes, auto-filters, tables, and comments
    console.log(sheet.part.sheetViews[0]?.pane?.state, sheet.part.autoFilter?.ref);
    console.log(sheet.tableParts().map((t) => [t.displayName, t.ref]));
    console.log(sheet.commentsPart()?.commentList.map((c) => [c.ref, c.text]));
}

console.log(wb.part.definedNames.map((dn) => [dn.name, dn.text]));
```

### 3. Inspect Unmodeled Blocks, Extensions, and Raw OPC (`rawXml()` / `rawPackage`)

```ts
import { openWorkbook } from 'ooxml-inspector';
import { XlsxError } from 'ooxml-inspector/xlsx';

try {
    const wb = openWorkbook(exportedBytes);
    const sheet = wb.sheet('Summary');

    // Lazy Part-level XmlDocument
    console.log(sheet?.rawXml().findFirst('extLst')?.rawStr());

    // Direct access to any OPC part in the archive
    console.log(wb.rawPackage.part('/xl/metadata.xml')?.contentType);
} catch (err) {
    if (err instanceof XlsxError) {
        console.error(err.code, err.path, err.message);
    }
}
```

See [`ooxml-inspector`](./packages/ooxml-inspector/README.md) and [`@ooxml-inspector/xlsx`](./packages/xlsx/README.md) for full export and API overviews.

## Comparison with Existing Tools

- **vs. general read/write spreadsheet libraries (`openpyxl`, `SheetJS`, `exceljs`, `calamine`, etc.)**:
  - Read/write libraries optimize for business data access and editing, often discarding or folding low-level XML facts such as cell `cm`/`vm` attributes, `<f t>` / `@ref`, cached empty formula strings (`t="str"` + `<v/>`) vs. uncached formulas, `row/@customHeight`, `x14` extensions, or `<mc:AlternateContent>` branches.
  - Features that the library has not yet implemented (such as dynamic array `xl/metadata.xml`, sparklines, or custom extension blocks) cannot be inspected through its API, forcing tests to fall back to ad-hoc ZIP + XML scripts. `ooxml-inspector` keeps a direct inspection path open through faithful Part models, lazy Part-level `rawXml()`, and `wb.rawPackage`.
- **vs. ad-hoc ZIP extraction + regex / raw XML scripts**: Hand-written scripts are brittle against attribute ordering, namespace prefixes, Transitional vs. Strict OOXML namespaces, and relative `.rels` target resolution.
- **vs. `.NET OpenXmlValidator`**: Tightly coupled to the .NET runtime and inconvenient to embed directly in TypeScript/Node test suites and evaluation runners.

## Packages

Install the top-level entry `ooxml-inspector` or `@ooxml-inspector/xlsx` directly. Lower-level packages are also published independently for direct OPC or XML inspection.

| Layer | Package | Responsibility | Version |
| --- | --- | --- | --- |
| Aggregate | [`ooxml-inspector`](./packages/ooxml-inspector/README.md) | Top-level entry package (currently supports `.xlsx`; `.docx` and `.pptx` not yet supported) | `0.1.0` |
| Format | [`@ooxml-inspector/xlsx`](./packages/xlsx/README.md) | Single-entry `.xlsx` / `.xlsm` / `.xltx` inspector (`openWorkbook`) with Facade, streamed faithful Part models, and lazy Part-level `rawXml()` | `0.1.0` |
| Foundation | [`@ooxml-inspector/opc`](./packages/opc/README.md) | Pure ECMA-376 Part 2 OPC container: ZIP unpacking, Part paths, faithful `[Content_Types].xml` & `*.rels` models with lazy `rawXml()` | `0.1.0` |
| Foundation | [`@ooxml-inspector/xml`](./packages/xml/README.md) | Pure W3C XML 1.0 + Namespaces streaming pull cursor (`readXml` / `XmlReader`) and on-demand tree (`XmlDocument`, `XmlNode`) | `0.1.0` |

## Development

```bash
pnpm install
pnpm check       # Biome lint & format check
pnpm build       # Build all workspace packages
pnpm typecheck   # TypeScript type checking
pnpm test        # Unit tests + real Excel fixture integration tests
```

## Documentation

- Domain glossary: [CONTEXT.md](./CONTEXT.md)
- Architecture overview: [docs/design/architecture.md](./docs/design/architecture.md)
- Module designs: [xml.md](./docs/design/xml.md) · [opc.md](./docs/design/opc.md) · [xlsx/README.md](./docs/design/xlsx/README.md) · [xlsx/styles.md](./docs/design/xlsx/styles.md)
- ECMA-376 & real Excel empirical notes: `docs/research/`
- Contributor & agent guidelines: [AGENTS.md](./AGENTS.md)

## License

[MIT](./LICENSE)
