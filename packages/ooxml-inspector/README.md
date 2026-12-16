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
import { openWorkbook } from 'ooxml-inspector';

const wb = openWorkbook(bytes);
const sheet = wb.sheet('Sheet1');

if (sheet) {
    // Facade for common queries, Part models for raw OOXML attributes, rawXml()/rawPackage for unmodeled blocks
    console.log(sheet.cellValue('A1')?.value);
    console.log(sheet.part.autoFilter?.ref);
    console.log(sheet.rawXml().root.name);
}
```

## Public Exports

- Root entry (`ooxml-inspector`):
  - `openWorkbook(bytes, options?)` & `OpenWorkbookOptions`: Convenience entry for `.xlsx` / `.xlsm` / `.xltx`.
  - `xlsx`: Namespace re-export of `@ooxml-inspector/xlsx`.
- Subpath (`ooxml-inspector/xlsx`):
  - Full re-export of `@ooxml-inspector/xlsx` (Facade, faithful Part models, and error types; see `@ooxml-inspector/xlsx` for usage details).

## Supported Formats

| Format | Status | Underlying Package |
| --- | --- | --- |
| `.xlsx` / `.xlsm` / `.xltx` | Supported | `@ooxml-inspector/xlsx` |
| `.docx` | Not yet supported | — |
| `.pptx` | Not yet supported | — |

## License

MIT
