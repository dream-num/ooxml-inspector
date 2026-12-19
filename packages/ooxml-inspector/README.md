# ooxml-inspector

English | [中文](./README.zh-CN.md)

Pure TypeScript read-only OOXML inspection umbrella package for tests, evaluations, and export verification, providing both high-level semantic queries and lossless low-level OOXML details. Supports SpreadsheetML (Excel: `.xlsx` / `.xlsm` / `.xltx`) and PresentationML (PowerPoint: `.pptx` / `.pptm` / `.potx`); WordprocessingML (Word: `.docx`) is not yet supported.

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

### Options & Error Handling

Both `openWorkbook(bytes, options?)` and `openPresentation(bytes, options?)` default to a `200 MiB` uncompressed ZIP limit (`maxUncompressedBytes`). Import full types and typed errors from the format subpaths:

```ts
import { openWorkbook } from 'ooxml-inspector';
import { DrawingMlError, XlsxError } from 'ooxml-inspector/xlsx';

try {
    const wb = openWorkbook(bytes, { maxUncompressedBytes: 50 * 1024 * 1024 });
    console.log(wb.worksheetAt(0)?.name);
} catch (err) {
    if (err instanceof XlsxError || err instanceof DrawingMlError) {
        console.error(err.code, err.path, err.message);
    }
}
```

## Exports & Companion Packages

| Entry Point / Package | Scope & Usage |
| --- | --- |
| `ooxml-inspector` | Exports `openWorkbook`, `OpenWorkbookOptions`, `xlsx`, `openPresentation`, `OpenPresentationOptions`, `pptx`, `PartDiagnostic`, `PartDiagnosticCode` |
| `ooxml-inspector/xlsx` | Re-exports all public symbols and types from `@ooxml-inspector/xlsx` (`.xlsx` / `.xlsm` / `.xltx`) |
| `ooxml-inspector/pptx` | Re-exports all public symbols and types from `@ooxml-inspector/pptx` (`.pptx` / `.pptm` / `.potx`) |
| `@ooxml-inspector/xlsx` / `@ooxml-inspector/pptx` | Install individually for single-format use; see each format package for full usage, Part tables, and caveats |
| `@ooxml-inspector/formula` / `@ooxml-inspector/opc` / `@ooxml-inspector/xml` | Install standalone for formula lexing/AST/shifting, pure OPC containers, or streaming XML |

`.docx` is not yet supported.

## License

MIT
