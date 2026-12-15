# ooxml-inspector

English | [中文](./README.zh-CN.md)

Read-only OOXML inspection entry package in pure TypeScript.

Currently supports SpreadsheetML (`.xlsx` / `.xlsm` / `.xltx`) via `@ooxml-inspector/xlsx`. WordprocessingML (`.docx`) and PresentationML (`.pptx`) are not yet supported.

## Runtime & Dependencies

- **Runtimes**: Node.js 20+, Bun, and modern browsers (ESM, pure TypeScript/JavaScript, no native bindings).
- **Peer dependencies**: None.

## Installation

```bash
pnpm add ooxml-inspector
```

## Quick Start

```ts
import { openWorkbook, xlsx } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const sheet = wb.sheet('Sheet1');
console.log(sheet?.dimension?.ref, sheet?.cellValue('A1')?.value);

// Or import full SpreadsheetML types and classes from the ./xlsx subpath
// import { openWorkbook, Workbook, Sheet, type Cell } from 'ooxml-inspector/xlsx';
console.log(wb instanceof xlsx.Workbook);
```

## Public Exports

- Root entry (`ooxml-inspector`):
  - `openWorkbook(bytes, options?)` & `OpenWorkbookOptions` — convenience entry for `.xlsx` / `.xlsm` / `.xltx`.
  - `xlsx` — full namespace re-export of `@ooxml-inspector/xlsx`.
- Subpath (`ooxml-inspector/xlsx`):
  - Full re-export of `@ooxml-inspector/xlsx` (`openWorkbook`, `Workbook`, `Sheet`, `resolveCellValue`, `XlsxError`, `WorkbookPart`, `SharedStringsPart`, `WorksheetPart`, `CellRange`, `SheetDimension`, `SheetFormatPr`, `Col`, `Row`, `Cell`, `CellFormula`, `MergeCell`, and related types).

## Supported Formats

| Format | Status | Underlying Package |
| --- | --- | --- |
| `.xlsx` / `.xlsm` / `.xltx` | Supported | `@ooxml-inspector/xlsx` |
| `.docx` | Not yet supported | — |
| `.pptx` | Not yet supported | — |

## License

MIT
