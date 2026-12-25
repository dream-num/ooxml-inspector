# @ooxml-inspector/docx

English | [中文](./README.zh-CN.md)

Read-only WordprocessingML (`.docx`) inspection in pure TypeScript. Open a Transitional or Strict document, inspect its main Part, background colors, paragraphs, and runs, and read core properties on demand.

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
console.log(doc.diagnostics());

const tree = doc.xmlDocument();
console.log(tree.root.child('body', tree.root.namespace)?.rawStr());
```

## Inspection boundaries

- `openDocument(bytes, options?)` and `FDocument.open(bytes, options?)` follow the package root `officeDocument` relationship. `maxUncompressedBytes` defaults to 200 MiB.
- A missing body yields `undefined`. An empty body yields `{ blocks: [] }`. The list includes only direct paragraphs in document order. Inspect `block.paragraph.content` for runs, bookmarks, hyperlinks, and simple fields (combined hyperlink and simple-field nesting is capped at 32 levels and deeper nesting throws `INVALID_DOCUMENT`). Runs retain text, special characters, and complex field markers.
- The reader checks the position of section properties. Use the XML tree for tables, section properties, drawings, and skipped wrappers. The model does not resolve links, evaluate fields, or compute layout.
- `doc.xmlDocument()` and `main.xmlDocument()` build and share one tree on first use. `doc.rawPart` and `doc.rawPackage` expose the underlying OPC data. `diagnostics()` only covers loaded Parts.

## Errors

`DocxError` reports `MISSING_DOCUMENT` for a missing, external, or unresolved main relationship and `INVALID_DOCUMENT` for invalid main document structure or modeled attributes. OPC and XML errors propagate unchanged.
