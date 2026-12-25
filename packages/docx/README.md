# @ooxml-inspector/docx

English | [中文](./README.zh-CN.md)

Read-only WordprocessingML (`.docx`) inspection in pure TypeScript. Open a Transitional or Strict document, inspect its main Part, background colors, paragraphs, runs, tables, and section properties, and read styles, numbering, settings, headers, footers, themes, and core properties on demand.

## Installation

```bash
pnpm add @ooxml-inspector/docx
```

ESM for Node.js 20+, Bun, and modern browsers. No native bindings or peer dependencies. The `ooxml-inspector` umbrella package also exports `openDocument`.

## Quick start

```ts
import { readFileSync } from 'node:fs';
import { openDocument } from '@ooxml-inspector/docx';

const doc = openDocument(readFileSync('report.docx'));
const main = doc.parts.document;
console.log(main.path, main.conformance, main.background, main.body?.blocks);
console.log(doc.parts.coreProperties()?.title);
console.log(doc.parts.styles()?.styles);
const numbering = doc.parts.numbering();
console.log(numbering?.abstractNums, numbering?.instances);
console.log(doc.parts.settings()?.evenAndOddHeaders);
console.log(doc.parts.theme()?.themeElements.clrScheme.name);
const section = main.body?.sectPr;
for (const ref of section?.headerReferences ?? []) {
    console.log(ref.type, doc.parts.header(ref.rId).blocks);
}
for (const ref of section?.footerReferences ?? []) {
    console.log(ref.type, doc.parts.footer(ref.rId).blocks);
}
console.log(doc.diagnostics());

const tree = doc.xmlDocument();
console.log(tree.root.child('body', tree.root.namespace)?.rawStr());
```

## Inspection boundaries

- `openDocument(bytes, options?)` and `FDocument.open(bytes, options?)` follow the package root `officeDocument` relationship. `maxUncompressedBytes` defaults to 200 MiB.
- A missing body yields `undefined`. An empty body yields `{ blocks: [], sectPr: undefined }`. Both `body.blocks` and `cell.blocks` retain direct paragraphs and tables in document order. Check `block.type` before accessing `block.paragraph` or `block.table`.
- Paragraphs retain runs, bookmarks, hyperlinks, and simple fields. Tables retain their declared grid, rows, cells, `gridSpan`, and `vMerge` properties (Transitional `hMerge` is skipped and remains available in the XML tree). A missing grid stays `undefined`. Nested tables and inline containers (hyperlinks and simple fields combined) have independent limits of 32 levels. Exceeding either throws the error for the containing Part.
- Inspect `body.sectPr` for the final section and `paragraph.pPr?.sectPr` for earlier sections. Pass each reference’s `rId` to `doc.parts.header(rId)` or `doc.parts.footer(rId)` to read its direct paragraphs and tables. References to the same Part share one instance across sections. The reader does not select a header or footer for a page, apply section inheritance, evaluate fields, or compute layout.
- `doc.parts.settings()` and `doc.parts.theme()` return `undefined` when the corresponding relationship is absent. Settings preserve zoom, default tab stops, revision tracking, document protection, the odd/even header switch, and compatibility entries. The theme exposes DrawingML color, font, and format schemes. Use the XML tree for skipped settings, drawings, and wrappers.
- `doc.parts.styles()` and `doc.parts.numbering()` follow separate main document relationships. Each returns `undefined` if its relationship is absent and caches the Part after a successful read. Styles retain duplicate IDs and multiple defaults in document order. Numbering retains abstract definitions, levels, and instance overrides. The reader does not compute inherited styles or list labels.
- If a numbering instance lacks the required `w:numId`, its `numId` stays `undefined` and the numbering Part reports `MISSING_REQUIRED_ATTRIBUTE`. An unresolved `abstractNumId` reference is preserved as declared.
- `doc.xmlDocument()` and `main.xmlDocument()` build and share one tree on first use. `doc.rawPart` and `doc.rawPackage` expose the underlying OPC data. `diagnostics()` only covers loaded Parts.

## Errors

`DocxError` reports `MISSING_DOCUMENT` for a missing, external, or unresolved main relationship and `INVALID_DOCUMENT` for invalid main document structure or modeled attributes. Invalid relationships or Part structure raise `INVALID_STYLES`, `INVALID_NUMBERING`, `INVALID_SETTINGS`, `INVALID_HEADER`, or `INVALID_FOOTER` when the corresponding Part is requested. A missing header or footer ID also raises the corresponding error.

Theme relationship and parsing failures raise `DrawingMlError` with `INVALID_THEME`. OPC errors and WordprocessingML XML errors propagate unchanged. Failed loads can be retried.
