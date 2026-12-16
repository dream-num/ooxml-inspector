# ooxml-inspector

English | [中文](./README.zh-CN.md)

Read-only OOXML inspection library in pure TypeScript, built for programmatic reading, unit testing, evaluation pipelines, and verifying exported Office files (currently supporting `.xlsx`).

## Core Characteristics

- **Read-only by design**: Focuses on accurate reading and inspection. It does not write or repack files, evaluate formulas, or render layouts, keeping models lightweight and side-effect free.
- **Three-level progressive inspection (Facade → Part → `rawXml()` / `rawPackage`)**: Use `Workbook` / `Sheet` Facade for common queries (sheets, cell values, rows, columns); drop down to streamed 1:1 faithful Part models when Facade does not wrap a feature or when you need exact OOXML attributes (omitted attributes remain `undefined`); use lazy cached Part-level `rawXml()` or `wb.rawPackage` for unmodeled features, `<extLst>` extensions, and custom parts without retaining a full XML tree in memory.
- **Pure TypeScript, zero native bindings**: Depends only on lightweight pure-JS libraries (`saxes` and `fflate`), running in Node.js 20+, Bun, and modern browsers without .NET or native toolchains.
- **Standards-strict layering**: Each package owns a single ECMA-376 or W3C specification boundary (`@ooxml-inspector/xml` → `@ooxml-inspector/opc` → `@ooxml-inspector/xlsx`), verified against ECMA-376 clauses and real Microsoft Excel fixtures.

## Comparison with Existing Tools

- **vs. general read/write spreadsheet libraries (`openpyxl`, `SheetJS`, `exceljs`, `calamine`, etc.)**:
  - Read/write libraries optimize for business data access and editing, often discarding or folding low-level XML facts such as cell `cm`/`vm` attributes, `<f t>` / `@ref`, cached empty formula strings (`t="str"` + `<v/>`) vs. uncached formulas, `row/@customHeight`, `x14` extensions, or `<mc:AlternateContent>` branches.
  - Features that the library has not yet implemented (such as dynamic array `xl/metadata.xml`, sparklines, or custom extension blocks) cannot be inspected through its API, forcing tests to fall back to ad-hoc ZIP + XML scripts. `ooxml-inspector` keeps a direct inspection path open through faithful Part models, lazy Part-level `rawXml()`, and `wb.rawPackage`.
- **vs. ad-hoc ZIP extraction + regex / raw XML scripts**: Hand-written scripts are brittle against attribute ordering, namespace prefixes, Transitional vs. Strict OOXML namespaces, and relative `.rels` target resolution.
- **vs. `.NET OpenXmlValidator`**: Tightly coupled to the .NET runtime and inconvenient to embed directly in TypeScript/Node test suites and evaluation runners.

## Packages

Format packages provide a single entry point and compose the lower-level packages internally. Lower-level packages are also published independently for direct OPC or XML inspection.

| Layer | Package | Responsibility | Version |
| --- | --- | --- | --- |
| Aggregate | [`ooxml-inspector`](./packages/ooxml-inspector/README.md) | Top-level entry package (currently exports `.xlsx` via `@ooxml-inspector/xlsx`; `.docx` and `.pptx` not yet supported) | `0.1.0` |
| Format | [`@ooxml-inspector/xlsx`](./packages/xlsx/README.md) | Single-entry `.xlsx` / `.xlsm` / `.xltx` inspector (`openWorkbook`) with Facade, streamed faithful Part models, and lazy Part-level `rawXml()` | `0.1.0` |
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
    // 1. Common tasks: inspect cells, resolved values, and layout via Facade
    const cell = sheet.cell('C1');
    const val = sheet.cellValue('C1');
    console.log(sheet.dimension?.ref, cell?.cm, cell?.f, val?.valueType, val?.value);

    // 2. Unwrapped features or exact OOXML attributes: read faithful Part models
    console.log(sheet.part.autoFilter?.ref);
    console.log(wb.stylesPart()?.cellXfs[cell?.s ?? 0]?.numFmtId);

    // 3. Unmodeled blocks, extensions, or custom parts: access rawXml() / rawPackage
    console.log('root:', sheet.rawXml().root.name);
    console.log('has metadata:', wb.rawPackage.part('/xl/metadata.xml') !== undefined);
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
