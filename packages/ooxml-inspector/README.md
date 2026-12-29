# ooxml-inspector

English | [中文](./README.zh-CN.md)

Pure TypeScript read-only OOXML inspection umbrella package for tests, evaluations, and export verification, providing both high-level semantic queries and lossless low-level OOXML details. Supports SpreadsheetML (Excel: `.xlsx` / `.xlsm` / `.xltx`), PresentationML (PowerPoint: `.pptx` / `.pptm` / `.potx`), and WordprocessingML (Word: `.docx`).

## Runtime & Dependencies

- **Runtime**: Node.js 20+, Bun, and modern browsers (ESM, pure JS/TS, no native bindings).
- **Peer Dependencies**: None.

## Installation

```bash
pnpm add ooxml-inspector
```

## Quick Start

### Inspect Excel (`.xlsx` / `.xlsm` / `.xltx`)

```ts
import { readFileSync } from 'node:fs';
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(readFileSync('report.xlsx'));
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
import { readFileSync } from 'node:fs';
import { openPresentation } from 'ooxml-inspector';

const pres = openPresentation(readFileSync('slides.pptx'));

for (const slide of pres.slides()) {
    console.log(slide.slideNumber, slide.hidden, slide.objects().map((o) => o.kind));
    for (const shape of slide.shapes()) console.log(shape.name, shape.text());
    console.log(slide.parts.notesSlide()?.cSld.spTree.children);
    console.log(slide.parts.charts().length, slide.parts.chartExs().length);
}
```

### Inspect Word (`.docx`)

```ts
import { readFileSync } from 'node:fs';
import { openDocument } from 'ooxml-inspector';

const doc = openDocument(readFileSync('report.docx'));
console.log(doc.text());

for (const block of doc.blocks()) {
    if (block.kind === 'paragraph') console.log(block.styleId, block.text());
}
console.log(doc.parts.styles()?.styles.length, doc.parts.comments()?.comments.length);
console.log(doc.parts.coreProperties()?.title);
```

### Options & Error Handling

`openWorkbook(bytes, options?)`, `openPresentation(bytes, options?)`, `openDocument(bytes, options?)`, and `openPackage(bytes, options?)` all default to a `200 MiB` uncompressed ZIP limit (`maxUncompressedBytes`). All typed error classes are exported from the root entry:

```ts
import {
    DrawingMlError,
    OpcError,
    XlsxError,
    XmlError,
    openWorkbook,
} from 'ooxml-inspector';

try {
    const wb = openWorkbook(bytes, { maxUncompressedBytes: 50 * 1024 * 1024 });
    console.log(wb.worksheetAt(0)?.name);
} catch (err) {
    if (
        err instanceof XlsxError ||
        err instanceof DrawingMlError ||
        err instanceof OpcError ||
        err instanceof XmlError
    ) {
        console.error(err.code, err.message);
    }
}
```

## Exports & Companion Packages

| Entry Point / Package | Scope & Usage |
| --- | --- |
| `ooxml-inspector` | Exports `openWorkbook`, `OpenWorkbookOptions`, `xlsx`, `openPresentation`, `OpenPresentationOptions`, `pptx`, `openDocument`, `OpenDocumentOptions`, `docx`, `openPackage`, `OpenPackageOptions`, `opc`, `xml`, `formula`, `XlsxError`, `PptxError`, `DocxError`, `DrawingMlError`, `OpcError`, `XmlError`, `FormulaError`, `PartDiagnostic`, `PartDiagnosticCode` |
| `ooxml-inspector/xlsx` | Re-exports all public symbols and types from `@ooxml-inspector/xlsx` (`.xlsx` / `.xlsm` / `.xltx`) |
| `ooxml-inspector/pptx` | Re-exports all public symbols and types from `@ooxml-inspector/pptx` (`.pptx` / `.pptm` / `.potx`) |
| `ooxml-inspector/docx` | Re-exports all public symbols and types from `@ooxml-inspector/docx` (`.docx`) |
| `ooxml-inspector/opc` | Re-exports all public symbols and types from `@ooxml-inspector/opc` (ECMA-376 Part 2 OPC container) |
| `ooxml-inspector/xml` | Re-exports all public symbols and types from `@ooxml-inspector/xml` (streaming `XmlReader` & `XmlDocument`) |
| `ooxml-inspector/formula` | Re-exports all public symbols and types from `@ooxml-inspector/formula` (formula lexer, AST & reference shifting) |
| `@ooxml-inspector/*` | Install any single format or foundation package standalone when you do not need the umbrella package |

## License

MIT
