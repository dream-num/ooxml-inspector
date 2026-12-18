# @ooxml-inspector/formula

English | [中文](./README.zh-CN.md)

Zero-dependency SpreadsheetML formula toolkit in pure TypeScript.

`@ooxml-inspector/formula` provides lossless A1 formula lexing (`tokenizeFormula`) aligned with ECMA-376 Part 1 §18.17 and `[MS-XLSX]` §2.2.2, including sheet / 3D / external workbook prefixes and table structured references.

## Runtime & Dependencies

- **Runtimes**: Node.js 20+, Bun, and modern browsers (ESM, pure TypeScript/JavaScript, zero runtime dependencies).
- **Peer dependencies**: None.

## Installation

```bash
pnpm add @ooxml-inspector/formula
```

## Quick Start

```ts
import { tokenizeFormula } from '@ooxml-inspector/formula';

// OOXML formulas do not include a leading "="
const tokens = tokenizeFormula("SUM('Q1''s Data'!A1:B2, Table1[@[Unit Price]])");

// Lossless guarantee: concatenating all token.raw values equals the original input
const reconstructed = tokens.map((token) => token.raw).join('');
console.log(reconstructed === "SUM('Q1''s Data'!A1:B2, Table1[@[Unit Price]])"); // true
```

## Public API

- `tokenizeFormula(source)`: Single-pass lossless lexer returning `readonly FormulaToken[]` with contiguous UTF-16 `TextRange` spans (`[start, end)`). Validates sheet prefixes and structured references up front.
- `FormulaToken`, `FormulaTokenType`: Pure lexical token definitions (`whitespace`, `number`, `string`, `error`, `ident`, `dollarAtom`, `sheetPrefix`, `structuredRef`, `operator`, `lparen`, `rparen`, `lbrace`, `rbrace`, `comma`, `semicolon`).
- `SheetPrefix`, `StructuredRefItem`, `StructuredRefSpec`: Structural types for sheet / 3D / external workbook prefixes and table structured references.
- `FormulaError`, `FormulaErrorCode`, `TextRange`: Typed error class, error codes, and 0-based half-open UTF-16 character range.

## License

MIT
