# ooxml-inspector

English | [中文](./README.zh-CN.md)

Read-only OOXML inspection library in pure TypeScript, built for programmatic reading, unit testing, evaluation pipelines, and verifying exported Office files (currently focused on `.xlsx`).

## Core Characteristics

- **Read-only by design**: Focuses strictly on faithful inspection. It does not write/repack files, evaluate formulas, or render layouts, keeping the model predictable and free of side effects.
- **Streaming pure-data Part models + lazy Part-level `rawXml()`**: Parsers stream XML via `XmlReader` directly into faithful 1:1 OOXML data models (`WorkbookPart`, `SharedStringsPart`, `StylesPart`, `WorksheetPart`, `TablePart`, `CommentsPart`, etc.) with no intermediate `XmlNode` tree retained per element. Part-level objects expose lazy cached `rawXml(): XmlDocument` alongside `wb.rawPackage` so unmodeled elements, extensions (`<extLst>`), and custom parts remain directly inspectable.
- **Faithful models separated from Facade queries**: Layer 1 preserves raw OOXML attributes and omitted optional values (`undefined`); Layer 2 (`Workbook`, `Sheet`, `resolveCellValue()`) provides cross-part semantic lookup over the in-memory models.
- **Pure TypeScript, zero native bindings**: Depends only on lightweight pure-JS libraries (`saxes` and `fflate`), running in Node.js 20+, Bun, and modern browsers without .NET or native toolchains.
- **Standards-strict layering**: Each package owns a single ECMA-376 / W3C specification boundary (`@ooxml-inspector/xml` → `@ooxml-inspector/opc` → `@ooxml-inspector/xlsx`), verified against both ECMA-376 clauses and real Microsoft Excel fixtures.

## Comparison with Existing Tools

- **vs. general read/write spreadsheet libraries (`openpyxl`, `SheetJS`, `exceljs`, `calamine`, etc.)**:
  - Read/write libraries optimize for business data access and editing, often discarding or folding low-level XML facts such as cell `cm`/`vm` attributes, `<f t>` / `@ref`, cached empty formula strings (`t="str"` + `<v/>`) vs. uncached formulas, `row/@customHeight`, `x14` extensions, or `<mc:AlternateContent>` branches.
  - Features that the library has not yet implemented (for example newer Excel dynamic array metadata, sparklines, or custom extension blocks) cannot be inspected at all through its API, forcing tests and evaluators to fall back to ad-hoc ZIP + XML scripts. `ooxml-inspector` avoids this dead end by exposing faithful Part-level models plus lazy cached `rawXml()` (`XmlDocument`) and OPC `rawPackage`.
- **vs. ad-hoc ZIP extraction + regex / raw XML scripts**: Hand-written scripts are brittle against attribute ordering, namespace prefixes, Transitional vs. Strict OOXML namespaces, and relative `.rels` target resolution.
- **vs. `.NET OpenXmlValidator`**: Tightly coupled to the .NET runtime and inconvenient to embed directly in TypeScript/Node test suites and evaluation runners.

## Packages

Format packages provide a single entry point and compose the lower-level packages internally. Lower-level packages are also published independently for direct OPC or XML inspection.

| Layer | Package | Responsibility | Version |
| --- | --- | --- | --- |
| Aggregate | [`ooxml-inspector`](./packages/ooxml-inspector/README.md) | Top-level entry package (currently exports `.xlsx` via `@ooxml-inspector/xlsx`; `.docx` and `.pptx` not yet supported) | `0.1.0` |
| Format | [`@ooxml-inspector/xlsx`](./packages/xlsx/README.md) | Single-entry `.xlsx` / `.xlsm` / `.xltx` inspector (`openWorkbook`): faithful streaming Part models (`WorkbookPart`, `SharedStringsPart`, `StylesPart`, `WorksheetPart`, `TablePart`, `CommentsPart`) + `Workbook`/`Sheet` Facade & lazy Part-level `rawXml()` | `0.1.0` |
| Foundation | [`@ooxml-inspector/opc`](./packages/opc/README.md) | Pure ECMA-376 Part 2 OPC container: ZIP unpacking, Part paths, faithful `[Content_Types].xml` & `*.rels` models with lazy `rawXml()` | `0.1.0` |
| Foundation | [`@ooxml-inspector/xml`](./packages/xml/README.md) | Pure W3C XML 1.0 + Namespaces streaming pull cursor (`readXml` / `XmlReader`) and on-demand tree (`XmlDocument`, `XmlNode`) | `0.1.0` |

## Quick Start

Install `ooxml-inspector` (or `@ooxml-inspector/xlsx` directly) to inspect `.xlsx` files without manually wiring OPC or XML layers:

```bash
pnpm add ooxml-inspector
```

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(exportedBytes);
const sheet = wb.sheet('Summary');

if (sheet) {
    // Faithful worksheet layout & cell attributes
    console.log(sheet.dimension?.ref);
    console.log(sheet.mergeCells.map((m) => m.ref));
    console.log(sheet.col(1)?.width, sheet.row(2)?.ht, sheet.row(2)?.customHeight);

    const cell = sheet.cell('C1');
    const val = sheet.cellValue('C1');
    console.log(cell?.cm, cell?.f, val?.valueType, val?.value);

    // Inspect unmodeled OOXML blocks or extensions via Part-level rawXml() / rawPackage
    console.log('root:', sheet.rawXml().root.name);
    console.log('has metadata part:', wb.rawPackage.part('/xl/metadata.xml') !== undefined);
}
```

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
