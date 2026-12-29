# ooxml-inspector

English | [中文](./README.zh-CN.md)

Pure TypeScript read-only OOXML inspection library for programmatic checks, unit tests, evaluations, and export verification, providing both high-level semantic queries and lossless low-level OOXML details across SpreadsheetML (Excel: `.xlsx` / `.xlsm` / `.xltx`), PresentationML (PowerPoint: `.pptx` / `.pptm` / `.potx`), and WordprocessingML (Word: `.docx`).

## Key Characteristics

- **Progressive Three-Level Inspection (Facade · Part Model · XML Tree)**: Drop down only as deep as your check requires; unaccessed related parts are never parsed.
- **Strictly Read-Only**: Focused on accurate inspection—no file writing, formula evaluation, or layout rendering.
- **Pure TypeScript, Zero Native Bindings**: Depends only on lightweight pure-JS libraries (`saxes`, `fflate`), running on Node.js 20+, Bun, and modern browsers.
- **Layered by Standard**: `@ooxml-inspector/xml` → `@ooxml-inspector/opc` → `@ooxml-inspector/drawingml` → `@ooxml-inspector/xlsx` / `@ooxml-inspector/pptx` / `@ooxml-inspector/docx`. Parsing rules draw on ECMA-376 and recorded Excel, PowerPoint, and Word behavior.

## Quick Start

Install the umbrella package `ooxml-inspector` (or `@ooxml-inspector/xlsx` / `@ooxml-inspector/pptx` / `@ooxml-inspector/docx` directly for single-format use):

```bash
pnpm add ooxml-inspector
```

### Three Inspection Levels (Facade → Part Model → XML Tree)

| Level | When to Use | Entry Point |
| --- | --- | --- |
| **Facade** (`F*` Semantics) | Everyday semantic queries, coordinate styles, formula expansion, MCE folding, and cross-part lookups | `FWorkbook` / `FWorksheet` / `FCell` / `FDrawingObject`; `FPresentation` / `FSlide` / `FSlideObject` / `FDocument` |
| **Part Model** (1:1 OOXML) | Verify raw OOXML attributes, read unwrapped features, or inspect typed / unknown `<extLst>` extensions | `wb.parts.*`, `ws.parts.*`, `pres.parts.*`, `slide.parts.*`, `doc.parts.*`, and element `.partModel` |
| **XML Tree & OPC** | Inspect unmodeled sections, raw `<mc:AlternateContent>` branches, or arbitrary package parts | `xmlDocument()` (lazy cached per part), `rawPackage` |

### Inspect Excel (`.xlsx` / `.xlsm` / `.xltx`)

```ts
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const ws = wb.worksheet('Summary');

if (ws) {
    const cell = ws.cell('C2');
    console.log(cell.valueType, cell.value, cell.formula()?.text);
    console.log(cell.style()?.font?.name, cell.style()?.numFmt.formatCode);
    console.log(ws.drawingObjects().map((o) => o.kind));
    console.log(ws.xmlDocument().findFirst('extLst')?.rawStr());
}
```

### Inspect PowerPoint (`.pptx` / `.pptm` / `.potx`)

```ts
import { openPresentation } from 'ooxml-inspector';

const pres = openPresentation(bytes);

for (const slide of pres.slides()) {
    console.log(slide.slideNumber, slide.hidden, slide.objects().map((o) => o.kind));
    for (const shape of slide.shapes()) console.log(shape.name, shape.text());
    console.log(slide.parts.notesSlide()?.cSld.spTree.children);
    console.log(slide.parts.charts().length, slide.parts.chartExs().length);
}
```

### Inspect Word (`.docx`)

```ts
import { openDocument } from 'ooxml-inspector';

const doc = openDocument(bytes);
console.log(doc.text());

for (const block of doc.blocks()) {
    if (block.kind === 'paragraph') console.log(block.styleId, block.text());
}
console.log(doc.parts.styles()?.styles.length, doc.parts.comments()?.comments.length);
console.log(doc.parts.coreProperties()?.title);
```

See [`ooxml-inspector`](./packages/ooxml-inspector/README.md), [`@ooxml-inspector/xlsx`](./packages/xlsx/README.md), [`@ooxml-inspector/pptx`](./packages/pptx/README.md), and [`@ooxml-inspector/docx`](./packages/docx/README.md) for full usage, Part tables, and error handling.

## Why Not Existing Libraries?

- **Compared to read/write libraries (`openpyxl`, `SheetJS`, `exceljs`, `calamine`, etc.)**: Editing libraries routinely discard low-level XML details (`cm`/`vm`, `f/@t` and `f/@ref`, cached empty strings vs. uncached formulas, `x14` extensions, `<mc:AlternateContent>` branches) and force custom ZIP/XML scripts for unsupported features. `ooxml-inspector` preserves a single lossless path from **Part Model → `xmlDocument()` → `rawPackage`**.
- **Compared to ad-hoc ZIP + regex/XML parsing**: Avoids brittle assumptions about namespace prefixes, Strict/Transitional variants, and relative `.rels` resolution.
- **Compared to `.NET OpenXmlValidator`**: No .NET runtime required; embeds directly into TypeScript / Node test and evaluation suites.

## Workspace Packages

| Layer | Package | Responsibility |
| --- | --- | --- |
| Entry | [`ooxml-inspector`](./packages/ooxml-inspector/README.md) | Top-level umbrella entry (supports `.xlsx`, `.pptx`, and `.docx`) |
| Format | [`@ooxml-inspector/xlsx`](./packages/xlsx/README.md) | Read-only Excel (`.xlsx` / `.xlsm` / `.xltx`) inspection entry (`openWorkbook`) |
| Format | [`@ooxml-inspector/pptx`](./packages/pptx/README.md) | Read-only PowerPoint (`.pptx` / `.pptm` / `.potx`) inspection entry (`openPresentation`) |
| Format | [`@ooxml-inspector/docx`](./packages/docx/README.md) | Read-only Word (`.docx`) inspection entry (`openDocument`) |
| Shared (Internal) | [`@ooxml-inspector/drawingml`](./packages/drawingml/README.md) | Internal shared streaming DrawingML (`a:` / `c:` / `cs:` / `cx:` / `dgm:`) parser |
| Foundation | [`@ooxml-inspector/formula`](./packages/formula/README.md) | Zero-dependency SpreadsheetML formula package (lexer, read-only AST, lossless reference shifting) |
| Foundation | [`@ooxml-inspector/opc`](./packages/opc/README.md) | Pure ECMA-376 Part 2 OPC container (ZIP, Parts, `[Content_Types].xml`, `*.rels`, `core.xml`) |
| Foundation | [`@ooxml-inspector/xml`](./packages/xml/README.md) | Pure W3C XML 1.0 + Namespaces streaming pull cursor (`XmlReader`) and on-demand tree (`XmlDocument`) |

## Local Development & Verification

```bash
pnpm install
pnpm check       # Biome lint & format check
pnpm build       # Build all workspace packages
pnpm typecheck   # TypeScript type-checking
pnpm test        # Unit tests + real Excel / PowerPoint fixture integration tests
```

## Documentation

- Domain glossary: [CONTEXT.md](./CONTEXT.md)
- Architecture overview: [docs/design/architecture.md](./docs/design/architecture.md)
- Module designs: [xml](./docs/design/xml.md) · [opc](./docs/design/opc.md) · [formula](./docs/design/formula.md) · [drawingml](./docs/design/drawingml/README.md) · [xlsx](./docs/design/xlsx/README.md) · [pptx](./docs/design/pptx/README.md) · [docx](./docs/design/docx/README.md)
- ECMA-376 & real Excel / PowerPoint / Word empirical notes: [docs/research/README.md](./docs/research/README.md)
- Contributor & agent guidelines: [AGENTS.md](./AGENTS.md)

## License

[MIT](./LICENSE)
